unit test_servers;

{$mode objfpc}{$H+}

{ Validação dos conectores contra bancos reais de teste. Cada banco só é testado
  se a variável de ambiente correspondente existir, no formato
  servidor|porta|banco|usuário|senha|biblioteca. Nunca aponte para produção: os
  testes criam e removem tabelas com prefixo exsql_. }

interface

uses
  fpcunit, testregistry, udbtypes, udbsession, uqueryexec, umetadata, ucatalog;

type
  TServerTest = class(TTestCase)
  private
    FKind: TDBType;
    FInfo: TConnectionInfo;
    FSession: TDBSession;
    FDone: Boolean;
    FDoneError: String;
    FService: TMetadataService;
    FColumnsOf: String;
    procedure Run(const aSQL: String);
    procedure TryRun(const aSQL: String);
    function Value(const aSQL: String): String;
    function FromClause: String;
    procedure Done(Sender: TObject);
    procedure MetadataChanged(aService: TMetadataService; const aKey: String);
  protected
    procedure SetUp; override;
    procedure TearDown; override;
  public
    constructor CreateFor(aKind: TDBType; const aName: String);
  published
    procedure ConectaEIdentifica;
    procedure RecusaSenhaErradaERecupera;
    procedure ExecutaEPreservaTipos;
    procedure LeTiposProprios;
    procedure ExportaEReimporta;
    procedure ControlaTransacao;
    procedure SessoesIndependentes;
    procedure ExibeResultadosEspeciais;
    procedure CriaRotinaPorScript;
    procedure CancelaConsulta;
    procedure LeMetadados;
    procedure RespeitaCriptografia;
    procedure LimitaGrandesResultados;
  end;

const
  VARIABLES: array[TDBType] of String = ('', 'EXSQL_TEST_MSSQL', 'EXSQL_TEST_FIREBIRD', 'EXSQL_TEST_POSTGRES',
    'EXSQL_TEST_MYSQL', 'EXSQL_TEST_MARIADB', '', 'EXSQL_TEST_ORACLE', 'EXSQL_TEST_ODBC');

function IsServerConfigured(aKind: TDBType): Boolean;
{ Dados da variável de ambiente; o chamador é dono do objeto. }
function ServerInfo(aKind: TDBType): TConnectionInfo;

implementation

uses
  Classes, SysUtils, StrUtils, Contnrs, DB, SQLDB, uexport, ucredentials, usqltext, uconnfactory;

constructor TServerTest.CreateFor(aKind: TDBType; const aName: String);
begin
  CreateWith(aName, '');
  FKind := aKind;
end;

function IsServerConfigured(aKind: TDBType): Boolean;
begin
  Result := (VARIABLES[aKind] <> '') and (GetEnvironmentVariable(VARIABLES[aKind]) <> '');
end;

function ServerInfo(aKind: TDBType): TConnectionInfo;
var
  Parts: array of String;
begin
  Parts := GetEnvironmentVariable(VARIABLES[aKind]).Split(['|']);
  if Length(Parts) <> 6 then
    raise Exception.Create('Formato: servidor|porta|banco|usuário|senha|biblioteca');
  Result := TConnectionInfo.Create;
  Result.aCodType := Ord(aKind);
  Result.aHost := Parts[0];
  Result.aPort := StrToIntDef(Parts[1], 0);
  Result.aDatabase := Parts[2];
  Result.aUser := Parts[3];
  if Parts[4] <> '' then
    Result.aPassword := ProtectSecret(Parts[4]);
  Result.aLibrary := Parts[5];
end;

procedure TServerTest.SetUp;
begin
  FInfo := ServerInfo(FKind);
  FSession := TDBSession.Create(FInfo);
end;

procedure TServerTest.TearDown;
begin
  try
    if FSession.Connected then
    begin
      TryRun('rollback');
      TryRun('drop table exsql_t');
      TryRun('commit');
    end;
  finally
    FSession.Free;
    FInfo.Free;
  end;
end;

procedure TServerTest.Run(const aSQL: String);
begin
  try
    RunStatement(FSession, aSQL).Free;
  except
    on E: Exception do
      raise Exception.Create(aSQL + ' => ' + E.Message);
  end;
end;

procedure TServerTest.TryRun(const aSQL: String);
begin
  try
    Run(aSQL);
  except
  end;
end;

function TServerTest.Value(const aSQL: String): String;
var
  Item: TExecResult;
begin
  try
    Item := RunStatement(FSession, aSQL);
  except
    on E: Exception do
      raise Exception.Create(aSQL + ' => ' + E.Message);
  end;
  try
    AssertNotNull('sem resultado: ' + aSQL, Item.Data);
    Result := Item.Data.Fields[0].AsString;
  finally
    Item.Free;
  end;
end;

function TServerTest.FromClause: String;
begin
  Result := '';
  if FKind = dbFirebird then Result := ' from rdb$database';
  if FKind = dbOracle then Result := ' from dual';
end;

procedure TServerTest.ConectaEIdentifica;
var
  Version: String;
begin
  FSession.Open;
  Version := FSession.Connection.GetConnectionInfo(citServerVersionString);
  WriteLn('  ', VARIABLES[FKind], ': ', Version);
  AssertEquals('1', Value('select 1' + FromClause));
end;

procedure TServerTest.RecusaSenhaErradaERecupera;
var
  Wrong: TConnectionInfo;
  Session: TDBSession;
  Raised: Boolean;
begin
  if FKind = dbODBC then Exit;
  Wrong := FInfo.Clone;
  Wrong.aPassword := ProtectSecret('senha-errada');
  Session := TDBSession.Create(Wrong);
  try
    Raised := False;
    try
      Session.Open;
    except
      Raised := True;
    end;
    AssertTrue('senha errada deveria falhar', Raised);
    AssertFalse(Session.Connected);
  finally
    Session.Free;
    Wrong.Free;
  end;
  FSession.Open;
  AssertEquals('1', Value('select 1' + FromClause));
end;

procedure TServerTest.ExecutaEPreservaTipos;
var
  Item: TExecResult;
  Stamp, Decimal: String;
begin
  FSession.Open;
  Stamp := 'timestamp';
  Decimal := 'decimal(15,2)';
  { O SQL do Access não aceita DECIMAL por ODBC; FLOAT vale nele e no SQL Server. }
  if FKind = dbODBC then Decimal := 'float';
  if FKind in [dbMySQL, dbMariaDB, dbMSSQL, dbODBC] then Stamp := 'datetime';
  Run('create table exsql_t (i integer, n ' + Decimal + ', s varchar(20), d ' + Stamp + ')');
  Run('commit');
  Item := RunStatement(FSession, 'insert into exsql_t values (7, 1234567.89, ''ação €'', ''2024-02-29 13:14:15'')');
  try
    AssertEquals('linhas afetadas', 1, Item.RowsAffected);
  finally
    Item.Free;
  end;
  Run('insert into exsql_t values (null, null, null, null)');
  Item := RunStatement(FSession, 'select i, n, s, d from exsql_t order by i desc');
  try
    AssertEquals(2, Item.Data.RecordCount);
    if Item.Data.Fields[0].IsNull then Item.Data.Next;
    AssertEquals(7, Item.Data.Fields[0].AsInteger);
    AssertEquals(1234567.89, Item.Data.Fields[1].AsFloat, 0.001);
    AssertEquals('ação €', Item.Data.Fields[2].AsString);
    AssertEquals('2024-02-29 13:14:15', FormatDateTime('yyyy-mm-dd hh:nn:ss', Item.Data.Fields[3].AsDateTime));
  finally
    Item.Free;
  end;
end;

{ Tipos que os drivers originais recusam, arredondam ou truncam. }
procedure TServerTest.LeTiposProprios;
var
  Item: TExecResult;
begin
  FSession.Open;
  Item := RunStatement(FSession, 'select cast(9999999999999.9999 as decimal(17,4)), cast(''<a>x</a>'' as xml), ' +
    'cast(''/1/'' as hierarchyid), N''日本''');
  try
    AssertEquals('99999999999999999', StringReplace(StringReplace(Item.Data.Fields[0].AsString, ',', '', []), '.', '', []));
    AssertEquals('<a>x</a>', Item.Data.Fields[1].AsString);
    AssertFalse(Item.Data.Fields[2].IsNull);
    AssertEquals('日本', Item.Data.Fields[3].AsString);
  finally
    Item.Free;
  end;
end;

{ O SQL INSERT exportado precisa recriar os mesmos dados no próprio banco. }
procedure TServerTest.ExportaEReimporta;
var
  Stamp, Blob, Decimal, FileName, First, Line, Table: String;
  Options: TExportOptions;
  Results: TObjectList;
  Content: TStringList;

  function Export: String;
  var
    Exporter: TFileExporter;
  begin
    Exporter := CreateExporter(FileName, Options);
    try
      RunStatement(FSession, 'select * from exsql_t order by i', 0, nil, Exporter).Free;
      Exporter.Save;
    finally
      Exporter.Free;
    end;
    Content.LoadFromFile(FileName);
    Result := Content.Text;
  end;

begin
  FSession.Open;
  Stamp := 'timestamp';
  Blob := 'blob';
  Decimal := 'decimal(18,4)';
  Line := '2024-02-29 13:14:15';
  case FKind of
    dbPostgres: Blob := 'bytea';
    dbMSSQL: Blob := 'varbinary(max)';
    dbODBC: Blob := '';
  end;
  if FKind in [dbMySQL, dbMariaDB, dbMSSQL, dbODBC] then Stamp := 'datetime';
  if FKind = dbODBC then Decimal := 'float';
  Table := 'create table exsql_t (i integer, n ' + Decimal + ', f double precision, s varchar(60), d ' + Stamp;
  if FKind = dbODBC then Table := StringReplace(Table, 'double precision', 'float', []);
  if FKind <> dbODBC then Table := Table + ', dia date, h time, b ' + Blob;
  Table := Table + ')';
  Run(Table);
  Run('commit');
  if FKind = dbODBC then
    Run('insert into exsql_t values (1, 12345678901.1234, 0.1, ''D''''Ávila; \ "x"'', ''' + Line + ''')')
  else
    Run('insert into exsql_t (i, n, f, s, d, dia, h) values (1, 12345678901.1234, 0.1, ''D''''Ávila; ' +
      IfThen(FKind in [dbMySQL, dbMariaDB], '\\', '\') + ' "x"'', ''' + Line + ''', ''2024-02-29'', ''13:14:15'')');
  case FKind of
    dbPostgres: Run('update exsql_t set b = ''\x00ff27''');
    dbMSSQL: Run('update exsql_t set b = 0x00ff27');
    dbODBC: ;
    else Run('update exsql_t set b = x''00ff27''');
  end;
  Run('insert into exsql_t (i) values (2)');
  Run('commit');

  FileName := GetTempFileName('', 'exsqlexp');
  Options := DefaultExportOptions;
  Options.Format := efSQL;
  Options.DBType := FKind;
  Options.TableName := 'exsql_t';
  Content := TStringList.Create;
  Results := TObjectList.Create(True);
  try
    First := Export;
    AssertEquals('duas linhas: ' + First, 2, Content.Count);
    AssertTrue(First, Pos('D''''Ávila; \', First) > 0);
    AssertTrue(First, Pos('12345678901.1234', First) > 0);
    if FKind <> dbODBC then AssertTrue(First, Pos('00FF27', First) > 0);
    Run('delete from exsql_t');
    RunStatements(FSession, SplitSQL(First, FKind), 0, nil, Results);
    AssertEquals(First, '', TExecResult(Results.Last).ErrorMessage);
    Run('commit');
    AssertEquals(First, Export);
  finally
    Results.Free;
    Content.Free;
    DeleteFile(FileName);
  end;
end;

procedure TServerTest.ControlaTransacao;
begin
  FSession.Open;
  Run('create table exsql_t (i integer)');
  Run('commit');
  Run('insert into exsql_t values (1)');
  AssertEquals('1', Value('select count(*) from exsql_t'));
  FSession.Transaction.Rollback;
  AssertEquals('rollback', '0', Value('select count(*) from exsql_t'));
  Run('insert into exsql_t values (1)');
  FSession.Transaction.Commit;
  { DDL no MySQL confirma sozinho; o que vier depois precisa voltar a ter transação. }
  Run('alter table exsql_t add j integer');
  Run('commit');
  Run('insert into exsql_t (i) values (2)');
  FSession.Transaction.Rollback;
  AssertEquals('commit e DDL', '1', Value('select count(*) from exsql_t'));
  FSession.AutoCommit := True;
  Run('insert into exsql_t (i) values (3)');
  FSession.Close;
  FSession.Open;
  AssertEquals('autocommit', '2', Value('select count(*) from exsql_t'));
end;

procedure TServerTest.SessoesIndependentes;
var
  Other: TDBSession;
  Item: TExecResult;
begin
  FSession.Open;
  Run('create table exsql_t (i integer)');
  Run('commit');
  Other := TDBSession.Create(FInfo);
  try
    Other.Open;
    Run('insert into exsql_t values (1)');
    if FKind = dbODBC then Exit;
    { No SQL Server, a leitura comum esperaria pela gravação pendente. }
    if FKind = dbMSSQL then
      Item := RunStatement(Other, 'select count(*) from exsql_t with (readpast)')
    else
      Item := RunStatement(Other, 'select count(*) from exsql_t');
    try
      AssertEquals(0, Item.Data.Fields[0].AsInteger);
    finally
      Item.Free;
    end;
  finally
    Other.Free;
  end;
end;

procedure TServerTest.ExibeResultadosEspeciais;
begin
  FSession.Open;
  Run('create table exsql_t (i integer)');
  Run('commit');
  case FKind of
    dbPostgres:
      begin
        AssertEquals('5', Value('values (5), (6)'));
        AssertEquals('9', Value('insert into exsql_t values (9) returning i'));
        AssertEquals('1', Value('select count(*) from exsql_t'));
        AssertTrue(Value('explain select * from exsql_t') <> '');
        AssertEquals('UTF8', Value('show client_encoding'));
        AssertEquals('12', Value('select ''12''::int'));
        Run('commit');
        Run('vacuum exsql_t');
      end;
    dbMySQL, dbMariaDB:
      begin
        AssertTrue(Value('show tables') <> '');
        AssertTrue(Value('explain select * from exsql_t') <> '');
        AssertTrue(Value('describe exsql_t') = 'i');
        if FKind = dbMariaDB then
          AssertEquals('9', Value('insert into exsql_t values (9) returning i'));
      end;
    dbFirebird:
      begin
        AssertEquals('9', Value('insert into exsql_t values (9) returning i'));
        AssertEquals('1', Value('select count(*) from exsql_t'));
      end;
  end;
end;

procedure TServerTest.CriaRotinaPorScript;
var
  Script, Call: String;
  Items: TObjectList;
  Statements: TSQLStatements;
begin
  Call := '';
  case FKind of
    dbPostgres:
      begin
        Script := 'create or replace function exsql_f() returns int as $$ begin return 41 + 1; end; $$ language plpgsql;' +
          ' select exsql_f(); drop function exsql_f();';
      end;
    dbMySQL, dbMariaDB:
      Script := 'drop procedure if exists exsql_f;'#10'DELIMITER //'#10'create procedure exsql_f() begin select 42; end//'#10 +
        'DELIMITER ;'#10'call exsql_f(); drop procedure exsql_f;';
    dbFirebird:
      Script := 'SET TERM ^ ;'#10'create or alter procedure exsql_f returns (x integer) as begin x = 42; suspend; end^'#10 +
        'SET TERM ; ^'#10'commit; select x from exsql_f; commit; drop procedure exsql_f; commit;';
    else
      Exit;
  end;
  FSession.Open;
  Statements := SplitSQL(Script, FKind);
  Items := TObjectList.Create(True);
  try
    RunStatements(FSession, Statements, 0, nil, Items);
    AssertEquals(TExecResult(Items.Last).SQL + ': ' + TExecResult(Items.Last).ErrorMessage,
      '', TExecResult(Items.Last).ErrorMessage);
    AssertEquals(Length(Statements), Items.Count);
    while Items.Count > 0 do
    begin
      if Assigned(TExecResult(Items[0]).Data) then
        Call := TExecResult(Items[0]).Data.Fields[0].AsString;
      Items.Delete(0);
    end;
    AssertEquals('42', Call);
  finally
    Items.Free;
  end;
end;

procedure TServerTest.Done(Sender: TObject);
begin
  FDone := True;
  FDoneError := TSQLExecThread(Sender).ErrorMessage;
  if TSQLExecThread(Sender).Results.Count > 0 then
    FDoneError := FDoneError + TExecResult(TSQLExecThread(Sender).Results.Last).ErrorMessage;
end;

procedure TServerTest.CancelaConsulta;
var
  Slow: String;
  Thread: TSQLExecThread;
  Start: QWord;
begin
  if not TDBSession.SupportsCancel(FKind) then Exit;
  case FKind of
    dbPostgres: Slow := 'select pg_sleep(20)';
    dbMySQL, dbMariaDB: Slow := 'select sleep(20) from (select 1 union select 2) q';
    dbFirebird: Slow := 'select count(*) from rdb$fields a, rdb$fields b, rdb$fields c, rdb$fields d';
    else Exit;
  end;
  FSession.Open;
  FDone := False;
  Thread := TSQLExecThread.Create(FSession, SplitSQL(Slow, FKind), 0, @Done);
  Thread.Start;
  Start := GetTickCount64;
  while GetTickCount64 - Start < 700 do
    CheckSynchronize(10);
  AssertFalse('a consulta deveria estar em andamento: ' + FDoneError, FDone);
  Thread.Cancel;
  FSession.RequestCancel;
  Start := GetTickCount64;
  while not FDone and (GetTickCount64 - Start < 8000) do
    CheckSynchronize(10);
  AssertTrue('o cancelamento não interrompeu a consulta', FDone);
  WriteLn('  cancelada em ', GetTickCount64 - Start, ' ms: ',
    StringReplace(Copy(FDoneError, 1, 90), LineEnding, ' ', [rfReplaceAll]));
  AssertEquals('a sessão continua utilizável', '1', Value('select 1' + FromClause));
end;

procedure TServerTest.MetadataChanged(aService: TMetadataService; const aKey: String);
begin
  if aKey <> '' then
    FColumnsOf := aKey
  else if aService.State = msFailed then
    FDoneError := aService.ErrorMessage;
end;

procedure TServerTest.LeMetadados;
var
  Limit: QWord;

  { Lê as colunas pelo serviço e devolve a quantidade. }
  function CountColumns(const aTable: String): Integer;
  var
    Item: TCatalogItem;
  begin
    Item := FService.FindRelation('', aTable);
    AssertNotNull('tabela não listada: ' + aTable, Item);
    FService.Request(ckColumn, Item.Schema, Item.Name);
    while (FColumnsOf <> TMetadataService.ListKey(ckColumn, Item.Schema, Item.Name)) and (GetTickCount64 < Limit) do
      CheckSynchronize(10);
    AssertEquals('', FService.ListError(ckColumn, Item.Schema, Item.Name));
    Result := FService.Items(ckColumn, Item.Schema, Item.Name).Count;
  end;

begin
  FSession.Open;
  TryRun('drop table ' + QuoteIdentifier(FKind, 'Exsql Mista'));
  Run('create table exsql_t (codigo integer, nome varchar(20))');
  if FKind <> dbODBC then
    Run('create table ' + QuoteIdentifier(FKind, 'Exsql Mista') + ' (x integer)');
  Run('commit');
  FColumnsOf := '';
  FDoneError := '';
  FService := TMetadataService.Create(FInfo, @MetadataChanged);
  FService.Start;
  try
    Limit := GetTickCount64 + 10000;
    while (FService.State = msConnecting) and (GetTickCount64 < Limit) do CheckSynchronize(10);
    AssertEquals('', FDoneError);
    AssertEquals(2, CountColumns('EXSQL_T'));
    if FKind <> dbODBC then
      AssertEquals('nome com espaço e maiúsculas', 1, CountColumns('exsql mista'));
    if HasSchemas(FKind) then
      AssertEquals(FService.DefaultSchema, FService.FindSchema(UpperCase(FService.DefaultSchema)));
  finally
    if FDoneError = '' then FService.Shutdown;
    Limit := GetTickCount64 + 5000;
    while (RunningMetadataServices > 0) and (GetTickCount64 < Limit) do CheckSynchronize(10);
    TryRun('rollback');
    TryRun('drop table ' + QuoteIdentifier(FKind, 'Exsql Mista'));
    TryRun('commit');
  end;
end;

const
  TESTS: array[0..10] of String = ('ExportaEReimporta', 'ConectaEIdentifica', 'RecusaSenhaErradaERecupera', 'ExecutaEPreservaTipos',
    'ControlaTransacao', 'SessoesIndependentes', 'ExibeResultadosEspeciais', 'CriaRotinaPorScript',
    'CancelaConsulta', 'LeMetadados', 'LimitaGrandesResultados');

{ A leitura por cursor e o limite da sessão não podem mudar o resultado, vazar para
  os comandos seguintes, nem encerrar a transação. }
procedure TServerTest.LimitaGrandesResultados;

  procedure Check(const aSQL: String; aMaxRows, aExpected: Integer; aTruncated: Boolean);
  var
    Item: TExecResult;
  begin
    Item := RunStatement(FSession, aSQL, aMaxRows);
    try
      AssertEquals(aSQL, aExpected, Item.RowsAffected);
      AssertEquals(aSQL, aTruncated, Item.Truncated);
      Item.Data.Last;
      AssertEquals('ordem', aExpected, Item.Data.Fields[0].AsInteger);
    finally
      Item.Free;
    end;
  end;

var
  Rows, Message: String;
begin
  FSession.Open;
  TryRun('drop table exsql_l');
  Run('create table exsql_l (a int)');
  FSession.Transaction.Commit;
  Run('insert into exsql_l values (1), (2), (3), (4), (5), (6), (7), (8), (9), (10)');
  { 10 x 10 x 10 x 5: mais de um bloco, e múltiplo exato do bloco com 4000. }
  Rows := 'select (x.a - 1) * 1000 + (y.a - 1) * 100 + (z.a - 1) * 10 + w.a as n from exsql_l x, exsql_l y, exsql_l z, ' +
    'exsql_l w where x.a <= %d order by 1';
  AssertTrue(FSession.Transaction.HasPendingWork);
  Check(Format(Rows, [5]), 0, 5000, False);
  Check(Format(Rows, [4]), 0, 4000, False);
  Check(Format(Rows, [5]), 100, 100, True);
  Check(Format(Rows, [5]), 5000, 5000, False);
  Check('select a from exsql_l order by a', 10, 10, False);
  Check('select a from exsql_l order by a', 9, 9, True);
  AssertTrue('a transação continua aberta', FSession.Transaction.HasPendingWork);
  if FKind <> dbPostgres then
    AssertTrue('o limite da sessão é restaurado', StrToQWord(Value('select concat(@@sql_select_limit)')) > 1000000);

  Message := '';
  try
    RunStatement(FSession, 'select inexistente from exsql_l', 100).Free;
  except
    on E: Exception do Message := E.Message;
  end;
  WriteLn('  ', StringReplace(Trim(Message), LineEnding, ' | ', [rfReplaceAll]));
  AssertTrue(Pos('inexistente', Message) > 0);
  AssertEquals('o cursor não aparece no erro', 0, Pos('CURSOR', Message));
  if FKind = dbPostgres then
  begin
    AssertTrue('posição na consulta original', Pos('LINE 1: select inexistente', Message) > 0);
    AssertTrue(Pos('Character: 8', Message) > 0);
  end;
  FSession.Transaction.Rollback;
  Run('drop table exsql_l');
  FSession.Transaction.Commit;
end;

{ EXSQL_TEST_TLS_CA: certificado da autoridade que assinou o do servidor. O
  servidor testado precisa oferecer criptografia. }
procedure TServerTest.RespeitaCriptografia;
var
  Info: TConnectionInfo;

  { A criptografia informada pelo servidor, ou o erro da conexão. }
  function Attempt(aMode: TTLSMode; const aCAFile, aHost: String; out aError: String): String;
  var
    Session: TDBSession;
  begin
    Result := '';
    aError := '';
    Info.aTLS := aMode;
    Info.aCAFile := aCAFile;
    if aHost <> '' then Info.aHost := aHost;
    Session := TDBSession.Create(Info);
    try
      try
        Session.Open;
        Result := Session.Encryption;
      except
        on E: Exception do aError := Trim(E.Message);
      end;
    finally
      Session.Free;
    end;
    WriteLn('  ', Ord(aMode), ': ', Result, ' ', StringReplace(Copy(aError, 1, 160), LineEnding, ' ', [rfReplaceAll]));
  end;

var
  CAFile, Error: String;
begin
  CAFile := GetEnvironmentVariable('EXSQL_TEST_TLS_CA');
  Info := ServerInfo(FKind);
  try
    Attempt(tlsDefault, '', '', Error);
    AssertEquals('', Error);
    AssertEquals('sem criptografia', '', Attempt(tlsDisable, '', '', Error));
    AssertEquals('', Error);
    AssertTrue('exigida', Attempt(tlsRequire, '', '', Error) <> '');
    AssertEquals('', Error);
    if FKind = dbFirebird then Exit;

    AssertTrue('verificada', Attempt(tlsVerify, CAFile, 'localhost', Error) <> '');
    AssertEquals('', Error);
    Attempt(tlsVerify, CAFile + '.outra', 'localhost', Error);
    AssertTrue('deve recusar outra autoridade', Error <> '');
    { O certificado só vale para localhost. }
    Attempt(tlsVerify, CAFile, '127.0.0.1', Error);
    AssertTrue('deve recusar outro nome', Error <> '');
  finally
    Info.Free;
  end;
end;

procedure RegisterServers;
var
  Kind: TDBType;
  Suite: TTestSuite;
  i: Integer;
begin
  for Kind := dbMSSQL to dbODBC do
    if IsServerConfigured(Kind) then
    begin
      Suite := TTestSuite.Create(VARIABLES[Kind]);
      for i := Low(TESTS) to High(TESTS) do
        { Os tipos usados na exportação não existem no Oracle. }
        if ((Kind <> dbOracle) or (TESTS[i] <> 'ExportaEReimporta')) and
           ((Kind in [dbPostgres, dbMySQL, dbMariaDB]) or (TESTS[i] <> 'LimitaGrandesResultados')) then
          Suite.AddTest(TServerTest.CreateFor(Kind, TESTS[i]));
      if Kind = dbMSSQL then Suite.AddTest(TServerTest.CreateFor(Kind, 'LeTiposProprios'));
      if (GetEnvironmentVariable('EXSQL_TEST_TLS_CA') <> '') and (TLSModesOf(Kind) <> []) then
        Suite.AddTest(TServerTest.CreateFor(Kind, 'RespeitaCriptografia'));
      GetTestRegistry.AddTest(Suite);
    end;
end;

initialization
  RegisterServers;

end.
