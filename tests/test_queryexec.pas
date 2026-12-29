unit test_queryexec;

{$mode objfpc}{$H+}

interface

uses
  fpcunit, testregistry, SQLDB, SQLite3Conn, uqueryexec;

type
  TQueryExecTest = class(TTestCase)
  private
    FFile: String;
    FConn: TSQLite3Connection;
    FTrans: TTabTransaction;
    FQuery: TSQLQuery;
    FScript: TSQLScript;
    FDone: Boolean;
    procedure Done;
    procedure ExpectError(const aSQL: String);
    function CountRows: Integer;
  protected
    procedure SetUp; override;
    procedure TearDown; override;
  published
    procedure InsertSobreviveAoSelect;
    procedure RollbackDesfazTudo;
    procedure LeituraNaoFicaPendente;
    procedure LeituraEnxergaDadosDeOutraConexao;
    procedure ErroPreservaTrabalhoAnterior;
    procedure ErroSemTrabalhoEncerraTransacao;
    procedure CommitDigitadoConfirma;
    procedure RollbackDigitadoDesfaz;
    procedure ScriptMostraUltimoSelect;
    procedure ScriptComRollbackMantemTransacao;
    procedure ScriptComSavepoint;
    procedure ScriptComErroMantemPendencia;
    procedure ThreadExecutaEAvisa;
  end;

implementation

uses
  Classes, SysUtils;

procedure TQueryExecTest.SetUp;
begin
  FFile := GetTempFileName('', 'exsql');
  FConn := TSQLite3Connection.Create(nil);
  FConn.DatabaseName := FFile;
  FTrans := TTabTransaction.Create(nil);
  FTrans.DataBase := FConn;
  FConn.Transaction := FTrans;
  FQuery := TSQLQuery.Create(nil);
  FQuery.DataBase := FConn;
  FQuery.Transaction := FTrans;
  FScript := TSQLScript.Create(nil);
  FScript.DataBase := FConn;
  FScript.Transaction := FTrans;
  FConn.Open;
  RunStatement(FQuery, FTrans, 'create table a (x integer)');
  FTrans.Commit;
end;

procedure TQueryExecTest.TearDown;
begin
  FScript.Free;
  FQuery.Free;
  FTrans.Free;
  FConn.Free;
  DeleteFile(FFile);
end;

function TQueryExecTest.CountRows: Integer;
begin
  RunStatement(FQuery, FTrans, 'select count(*) from a');
  Result := FQuery.Fields[0].AsInteger;
end;

procedure TQueryExecTest.ExpectError(const aSQL: String);
var
  Raised: Boolean;
begin
  Raised := False;
  try
    RunStatement(FQuery, FTrans, aSQL);
  except
    Raised := True;
  end;
  AssertTrue('deveria falhar: ' + aSQL, Raised);
end;

procedure TQueryExecTest.InsertSobreviveAoSelect;
begin
  AssertEquals(1, RunStatement(FQuery, FTrans, 'insert into a values (1)'));
  AssertEquals(1, CountRows);
  AssertTrue(FTrans.HasPendingWork);
  FTrans.Commit;
  AssertFalse(FTrans.HasPendingWork);
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.RollbackDesfazTudo;
begin
  RunStatement(FQuery, FTrans, 'insert into a values (1)');
  RunStatement(FQuery, FTrans, 'insert into a values (2)');
  FTrans.Rollback;
  AssertEquals(0, CountRows);
end;

procedure TQueryExecTest.LeituraNaoFicaPendente;
begin
  CountRows;
  AssertTrue(FTrans.Active);
  AssertFalse(FTrans.HasPendingWork);
end;

procedure TQueryExecTest.LeituraEnxergaDadosDeOutraConexao;
var
  Conn: TSQLite3Connection;
  Trans: TSQLTransaction;
begin
  FTrans.Rollback;
  FConn.ExecuteDirect('END');
  FConn.ExecuteDirect('PRAGMA journal_mode = WAL');
  FConn.ExecuteDirect('BEGIN');
  FTrans.Rollback;
  AssertEquals(0, CountRows);
  Conn := TSQLite3Connection.Create(nil);
  Trans := TSQLTransaction.Create(nil);
  try
    Conn.DatabaseName := FFile;
    Conn.Transaction := Trans;
    Conn.Open;
    Conn.ExecuteDirect('insert into a values (1)');
    Trans.Commit;
  finally
    Trans.Free;
    Conn.Free;
  end;
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ErroPreservaTrabalhoAnterior;
begin
  RunStatement(FQuery, FTrans, 'insert into a values (1)');
  ExpectError('insert into inexistente values (1)');
  AssertTrue(FTrans.HasPendingWork);
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ErroSemTrabalhoEncerraTransacao;
begin
  ExpectError('insert into inexistente values (1)');
  AssertFalse(FTrans.Active);
end;

procedure TQueryExecTest.CommitDigitadoConfirma;
begin
  RunStatement(FQuery, FTrans, 'insert into a values (1)');
  RunStatement(FQuery, FTrans, 'commit');
  AssertFalse(FTrans.HasPendingWork);
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.RollbackDigitadoDesfaz;
begin
  RunStatement(FQuery, FTrans, 'insert into a values (1)');
  RunStatement(FQuery, FTrans, 'rollback');
  AssertEquals(0, CountRows);
end;

procedure TQueryExecTest.ScriptMostraUltimoSelect;
begin
  RunStatement(FQuery, FTrans, 'insert into a values (1)');
  RunScript(FQuery, FScript, FTrans, 'insert into a values (2); select count(*) from a;');
  AssertTrue(FQuery.Active);
  AssertEquals(2, FQuery.Fields[0].AsInteger);
  AssertTrue(FTrans.HasPendingWork);
end;

procedure TQueryExecTest.ScriptComRollbackMantemTransacao;
begin
  RunScript(FQuery, FScript, FTrans,
    'insert into a values (1); commit; insert into a values (2); rollback; insert into a values (3);');
  AssertEquals(2, CountRows);
  { O terceiro INSERT ainda precisa estar em transação, e não gravado direto. }
  FTrans.Rollback;
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ScriptComSavepoint;
begin
  RunScript(FQuery, FScript, FTrans,
    'insert into a values (1); savepoint s1; insert into a values (2); rollback to savepoint s1;');
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.ScriptComErroMantemPendencia;
begin
  try
    RunScript(FQuery, FScript, FTrans, 'insert into a values (1); insert into inexistente values (1);');
    Fail('deveria falhar');
  except
    on E: EAssertionFailedError do raise;
    on E: Exception do ;
  end;
  AssertTrue(FTrans.HasPendingWork);
  AssertEquals(1, CountRows);
end;

procedure TQueryExecTest.Done;
begin
  FDone := True;
end;

procedure TQueryExecTest.ThreadExecutaEAvisa;
var
  Limit: QWord;
begin
  FDone := False;
  TSQLExecThread.Create(FQuery, FScript, FTrans, False, 'insert into a values (1)', @Done).Start;
  Limit := GetTickCount64 + 5000;
  while not FDone and (GetTickCount64 < Limit) do
    CheckSynchronize(10);
  AssertTrue('thread não avisou o término', FDone);
  AssertEquals(1, CountRows);
end;

initialization
  RegisterTest(TQueryExecTest);

end.
