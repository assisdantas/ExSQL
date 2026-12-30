unit test_queryexec;

{$mode objfpc}{$H+}

interface

uses
  fpcunit, testregistry, udbsession, uqueryexec, usqltext;

type
  TQueryExecTest = class(TTestCase)
  private
    FFile: String;
    FSession: TDBSession;
    FDone: Boolean;
    FDoneResults: Integer;
    FDoneError: String;
    function NewSession: TDBSession;
    procedure Done(Sender: TObject);
    procedure WaitDone;
    procedure Run(const aSQL: String);
    procedure ExpectError(const aSQL: String);
    function Value(const aSQL: String): String;
    function CountRows: Integer;
  protected
    procedure SetUp; override;
    procedure TearDown; override;
  published
    procedure InsertSobreviveAoSelect;
    procedure RollbackDesfazTudo;
    procedure LeituraNaoDeixaTransacaoAberta;
    procedure ErroPreservaTrabalhoAnterior;
    procedure ErroSemTrabalhoEncerraTransacao;
    procedure ComandosDeTransacaoDigitados;
    procedure ResultadoSobreviveAoCommit;
    procedure ScriptTemUmResultadoPorInstrucao;
    procedure ScriptComRollbackMantemTransacao;
    procedure ScriptComSavepoint;
    procedure ScriptParaNoErroEInformaALinha;
    procedure ExibeResultadoSemSelect;
    procedure RespeitaLimiteDeLinhas;
    procedure LimitaMemoriaDoResultado;
    procedure PreservaTiposETextos;
    procedure ColunasRepetidasESemNome;
    procedure DoisPontosNaoViramParametro;
    procedure AutoCommitGravaCadaComando;
    procedure ExecutaForaDeTransacao;
    procedure SessoesDaMesmaConexaoSaoIndependentes;
    procedure EnxergaTabelaCriadaPorOutraSessao;
    procedure ThreadExecutaEAvisa;
    procedure CancelaConsultaEmAndamento;
    procedure AbandonaSessao;
  end;

implementation

uses
  Classes, SysUtils, Contnrs, DB, udbtypes;

const
  LENTA = 'with recursive n(x) as (select 1 union all select x + 1 from n where x < 2000000000) select count(*) from n';

function TQueryExecTest.NewSession: TDBSession;
var
  Info: TConnectionInfo;
begin
  Info := TConnectionInfo.Create;
  try
    Info.aCodType := Ord(dbSQLite3);
    Info.aDatabase := FFile;
    Result := TDBSession.Create(Info);
  finally
    Info.Free;
  end;
end;

procedure TQueryExecTest.SetUp;
begin
  FFile := GetTempFileName('', 'exsql');
  FSession := NewSession;
  FSession.Open;
  Run('create table a (x integer)');
  FSession.Transaction.Commit;
end;

procedure TQueryExecTest.TearDown;
begin
  FSession.Free;
  DeleteFile(FFile);
end;

procedure TQueryExecTest.Run(const aSQL: String);
begin
  RunStatement(FSession, aSQL).Free;
end;

function TQueryExecTest.Value(const aSQL: String): String;
var
  Item: TExecResult;
begin
  Item := RunStatement(FSession, aSQL);
  try
    AssertNotNull('sem resultado: ' + aSQL, Item.Data);
    Result := Item.Data.Fields[0].AsString;
  finally
    Item.Free;
  end;
end;

function TQueryExecTest.CountRows: Integer;
begin
  Result := StrToInt(Value('select count(*) from a'));
end;

procedure TQueryExecTest.ExpectError(const aSQL: String);
var
  Raised: Boolean;
begin
  Raised := False;
  try
    Run(aSQL);
  except
    Raised := True;
  end;
  AssertTrue('deveria falhar: ' + aSQL, Raised);
end;

procedure TQueryExecTest.InsertSobreviveAoSelect;
begin
  Run('insert into a values (1)');
  AssertEquals(1, CountRows);
  AssertTrue(FSession.Transaction.HasPendingWork);
  FSession.Transaction.Commit;
  AssertFalse(FSession.Transaction.HasPendingWork);
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.RollbackDesfazTudo;
begin
  Run('insert into a values (1)');
  Run('insert into a values (2)');
  FSession.Transaction.Rollback;
  AssertEquals(0, CountRows);
end;

procedure TQueryExecTest.LeituraNaoDeixaTransacaoAberta;
begin
  CountRows;
  AssertFalse(FSession.Transaction.Active);
end;

procedure TQueryExecTest.ErroPreservaTrabalhoAnterior;
begin
  Run('insert into a values (1)');
  ExpectError('insert into inexistente values (1)');
  AssertTrue(FSession.Transaction.HasPendingWork);
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ErroSemTrabalhoEncerraTransacao;
begin
  ExpectError('insert into inexistente values (1)');
  AssertFalse(FSession.Transaction.Active);
end;

procedure TQueryExecTest.ComandosDeTransacaoDigitados;
begin
  Run('begin');
  Run('insert into a values (1)');
  Run('commit');
  AssertFalse(FSession.Transaction.HasPendingWork);
  Run('insert into a values (2)');
  Run('rollback');
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ResultadoSobreviveAoCommit;
var
  Item: TExecResult;
begin
  Run('insert into a values (7)');
  Item := RunStatement(FSession, 'select x from a');
  try
    FSession.Transaction.Commit;
    AssertTrue(Item.Data.Active);
    AssertEquals(7, Item.Data.Fields[0].AsInteger);
    FSession.Close;
    AssertEquals(1, Item.Data.RecordCount);
  finally
    Item.Free;
  end;
end;

procedure TQueryExecTest.ScriptTemUmResultadoPorInstrucao;
var
  Items: TObjectList;
begin
  Items := TObjectList.Create(True);
  try
    RunStatements(FSession, SplitSQL('insert into a values (1); insert into a values (2);'#10 +
      'select x from a order by x; select count(*) from a;', dbSQLite3), 0, nil, Items);
    AssertEquals(4, Items.Count);
    AssertNull(TExecResult(Items[0]).Data);
    AssertEquals(1, TExecResult(Items[0]).RowsAffected);
    AssertEquals(2, TExecResult(Items[2]).Data.RecordCount);
    AssertEquals(2, TExecResult(Items[2]).Line);
    AssertEquals(2, TExecResult(Items[3]).Data.Fields[0].AsInteger);
    AssertTrue(FSession.Transaction.HasPendingWork);
  finally
    Items.Free;
  end;
end;

procedure TQueryExecTest.ScriptComRollbackMantemTransacao;
var
  Items: TObjectList;
begin
  Items := TObjectList.Create(True);
  try
    RunStatements(FSession, SplitSQL('insert into a values (1); commit; insert into a values (2); rollback; ' +
      'insert into a values (3);', dbSQLite3), 0, nil, Items);
  finally
    Items.Free;
  end;
  AssertEquals(2, CountRows);
  { O terceiro INSERT ainda precisa estar em transação, e não gravado direto. }
  FSession.Transaction.Rollback;
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ScriptComSavepoint;
begin
  Run('insert into a values (1)');
  Run('savepoint s1');
  Run('insert into a values (2)');
  Run('rollback to savepoint s1');
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ScriptParaNoErroEInformaALinha;
var
  Items: TObjectList;
begin
  Items := TObjectList.Create(True);
  try
    RunStatements(FSession, SplitSQL('insert into a values (1);'#10'insert into inexistente values (1);'#10 +
      'insert into a values (2);', dbSQLite3), 0, nil, Items);
    AssertEquals(2, Items.Count);
    AssertEquals('', TExecResult(Items[0]).ErrorMessage);
    AssertTrue(TExecResult(Items[1]).ErrorMessage <> '');
    AssertEquals(2, TExecResult(Items[1]).Line);
  finally
    Items.Free;
  end;
  AssertTrue(FSession.Transaction.HasPendingWork);
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ExibeResultadoSemSelect;
begin
  AssertEquals('5', Value('values (5)'));
  AssertEquals('9', Value('insert into a values (9) returning x'));
  AssertEquals('RETURNING executa uma única vez', 1, CountRows);
  AssertEquals('0', Value('pragma user_version'));
  AssertTrue(Value('explain query plan select * from a') <> '');
end;

procedure TQueryExecTest.RespeitaLimiteDeLinhas;
var
  Item: TExecResult;
begin
  Item := RunStatement(FSession, 'values (1), (2), (3)', 2);
  try
    AssertTrue(Item.Truncated);
    AssertEquals(2, Item.Data.RecordCount);
  finally
    Item.Free;
  end;
  Item := RunStatement(FSession, 'values (1), (2), (3)', 3);
  try
    AssertFalse('limite igual ao total', Item.Truncated);
  finally
    Item.Free;
  end;
end;

procedure TQueryExecTest.LimitaMemoriaDoResultado;
const
  ROWS = 'with recursive s as (select 1 as n union all select n + 1 from s where n < 20000) select n, ''abc'' as t from s';
var
  Item: TExecResult;
  Saved: Int64;
begin
  { Passa pelas várias descargas do registro de alterações. }
  Item := RunStatement(FSession, ROWS, 0);
  try
    AssertFalse(Item.Truncated);
    AssertEquals(20000, Item.Data.RecordCount);
    Item.Data.Last;
    AssertEquals(20000, Item.Data.Fields[0].AsInteger);
  finally
    Item.Free;
  end;

  Saved := MaxResultBytes;
  MaxResultBytes := 100000;
  try
    Item := RunStatement(FSession, ROWS, 0);
    try
      AssertTrue(Item.Truncated);
      AssertTrue(Item.MemoryLimited);
      AssertTrue((Item.Data.RecordCount > 0) and (Item.Data.RecordCount < 20000));
    finally
      Item.Free;
    end;
  finally
    MaxResultBytes := Saved;
  end;
end;

procedure TQueryExecTest.PreservaTiposETextos;
var
  Item: TExecResult;
begin
  Run('create table t (i integer, f double, s varchar(10), m text, b blob, d datetime, n varchar(5))');
  Run('insert into t values (9007199254740993, 1.5, ''ação'', ''çãé'', x''0001ff'', ''2024-02-29 13:14:15'', null)');
  Item := RunStatement(FSession, 'select * from t');
  try
    AssertEquals('9007199254740993', Item.Data.FieldByName('i').AsString);
    AssertEquals(1.5, Item.Data.FieldByName('f').AsFloat, 0);
    AssertEquals('ação', Item.Data.FieldByName('s').AsString);
    AssertEquals('çãé', Item.Data.FieldByName('m').AsString);
    AssertEquals(3, Length(Item.Data.FieldByName('b').AsBytes));
    AssertEquals('2024-02-29 13:14:15',
      FormatDateTime('yyyy-mm-dd hh:nn:ss', Item.Data.FieldByName('d').AsDateTime));
    AssertTrue(Item.Data.FieldByName('n').IsNull);
  finally
    Item.Free;
  end;
end;

procedure TQueryExecTest.ColunasRepetidasESemNome;
var
  Item: TExecResult;
begin
  Item := RunStatement(FSession, 'select 1 as x, 2 as x, 3 as "", 4 as ""');
  try
    AssertEquals(4, Item.Data.FieldCount);
    AssertEquals(2, Item.Data.Fields[1].AsInteger);
    AssertEquals(4, Item.Data.Fields[3].AsInteger);
  finally
    Item.Free;
  end;
end;

procedure TQueryExecTest.DoisPontosNaoViramParametro;
begin
  AssertEquals('10:30', Value('select ''10:30'' /* :a */'));
end;

procedure TQueryExecTest.AutoCommitGravaCadaComando;
begin
  FSession.AutoCommit := True;
  Run('insert into a values (1)');
  AssertFalse(FSession.Transaction.Active);
  FSession.Close;
  FSession.Open;
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ExecutaForaDeTransacao;
begin
  Run('vacuum');
  Run('pragma journal_mode = wal');
  AssertEquals('wal', Value('pragma journal_mode'));
  Run('insert into a values (1)');
  ExpectError('vacuum');
  AssertEquals('a recusa preserva as pendências', 1, CountRows);
  AssertTrue(FSession.Transaction.HasPendingWork);
  FSession.Transaction.Rollback;
  AssertEquals(0, CountRows);
end;

procedure TQueryExecTest.SessoesDaMesmaConexaoSaoIndependentes;
var
  Other: TDBSession;
begin
  Other := NewSession;
  try
    Other.Open;
    Run('insert into a values (1)');
    with RunStatement(Other, 'select count(*) from a') do
    try
      AssertEquals('alteração pendente não aparece na outra', 0, Data.Fields[0].AsInteger);
    finally
      Free;
    end;
    FSession.Transaction.Commit;
    with RunStatement(Other, 'select count(*) from a') do
    try
      AssertEquals(1, Data.Fields[0].AsInteger);
    finally
      Free;
    end;
  finally
    Other.Free;
  end;
end;

procedure TQueryExecTest.Done(Sender: TObject);
begin
  FDone := True;
  FDoneResults := TSQLExecThread(Sender).Results.Count;
  FDoneError := TSQLExecThread(Sender).ErrorMessage;
  if FDoneResults > 0 then
    FDoneError := FDoneError + TExecResult(TSQLExecThread(Sender).Results.Last).ErrorMessage;
end;

procedure TQueryExecTest.WaitDone;
var
  Limit: QWord;
begin
  Limit := GetTickCount64 + 5000;
  while not FDone and (GetTickCount64 < Limit) do
    CheckSynchronize(10);
  AssertTrue('thread não avisou o término', FDone);
end;

procedure TQueryExecTest.EnxergaTabelaCriadaPorOutraSessao;
var
  Other: TDBSession;
begin
  Other := NewSession;
  try
    Other.Open;
    RunStatement(Other, 'select count(*) from a').Free;
    Run('create table nova (x integer)');
    FSession.Transaction.Commit;
    RunStatement(Other, 'select count(*) from nova').Free;
  finally
    Other.Free;
  end;
end;

procedure TQueryExecTest.ThreadExecutaEAvisa;
begin
  FDone := False;
  FSession.Close;
  TSQLExecThread.Create(FSession, SplitSQL('insert into a values (1); select 1', dbSQLite3), 0, @Done).Start;
  WaitDone;
  AssertEquals('', FDoneError);
  AssertEquals(2, FDoneResults);
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.CancelaConsultaEmAndamento;
var
  Thread: TSQLExecThread;
begin
  Run('insert into a values (1)');
  FDone := False;
  Thread := TSQLExecThread.Create(FSession, SplitSQL(LENTA + '; select 1', dbSQLite3), 0, @Done);
  Thread.Start;
  Sleep(150);
  AssertFalse(FDone);
  Thread.Cancel;
  TCancelThread.Create(FSession, nil).Start;
  WaitDone;
  AssertEquals('a instrução seguinte não roda', 1, FDoneResults);
  AssertTrue(FDoneError <> '');
  AssertTrue('cancelar mantém o trabalho pendente', FSession.Transaction.HasPendingWork);
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.AbandonaSessao;
var
  Thread: TSQLExecThread;
  Abandoned: TDBSession;
  Limit: QWord;
begin
  FDone := False;
  Run('insert into a values (1)');
  Abandoned := FSession;
  Thread := TSQLExecThread.Create(Abandoned, SplitSQL(LENTA, dbSQLite3), 0, @Done);
  Thread.Start;
  Sleep(100);
  Thread.Abandon;
  FSession := NewSession;
  FSession.Open;
  AssertEquals('a nova sessão funciona enquanto a antiga termina', 0, CountRows);
  { Só para o teste terminar logo; fora daqui o banco responde sozinho. }
  Abandoned.RequestCancel;
  Limit := GetTickCount64 + 5000;
  repeat
    CheckSynchronize(10);
    try
      Run('insert into a values (2)');
      Break;
    except
      { O arquivo segue bloqueado até a sessão antiga desfazer. }
    end;
  until GetTickCount64 > Limit;
  AssertFalse('sessão abandonada não avisa', FDone);
  AssertEquals(1, CountRows);
end;

initialization
  RegisterTest(TQueryExecTest);

end.
