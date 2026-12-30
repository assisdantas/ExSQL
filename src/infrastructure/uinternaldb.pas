unit uinternaldb;

{$mode ObjFPC}{$H+}

{ Banco interno do ExSQL (conexões, histórico, consultas favoritas e snippets) e suas migrações. A versão do
  esquema fica em PRAGMA user_version. }

interface

uses
  SysUtils, SQLDB, SQLDBLib, SQLite3Conn;

type
  EInternalDatabase = class(Exception);

const
  SCHEMA_VERSION = 4;

var
  MainConn: TSQLite3Connection;
  MainTrans: TSQLTransaction;

procedure LoadSQLiteLibrary(const aFileName: String);
{ Cria aTarget quando ele não existe, aproveitando os dados de aLegacy se houver.
  O arquivo só recebe o nome definitivo depois de pronto; aLegacy não é alterado. }
procedure PrepareInternalDatabase(const aTarget, aLegacy: String);
{ Abre o banco em MainConn/MainTrans e aplica as migrações pendentes. }
procedure OpenInternalDatabase(const aFileName: String);
procedure CloseInternalDatabase;

implementation

uses
  Classes, sqlite3dyn, ucredentials, ulegacycipher, udbtypes, usqlsecrets;

var
  LibLoader: TSQLDBLibraryLoader;

procedure LoadSQLiteLibrary(const aFileName: String);
begin
  if Assigned(LibLoader) then Exit;
  LibLoader := TSQLDBLibraryLoader.Create(nil);
  try
    LibLoader.ConnectionType := 'sqlite3';
    LibLoader.LibraryName := aFileName;
    LibLoader.Enabled := True;
    LibLoader.LoadLibrary;
    { O SQLDB usa sqlite3_prepare, que falha com "database schema has changed"
      quando outra conexão altera a estrutura. A versão nova, de mesma
      assinatura, prepara o comando de novo sozinha. }
    Pointer(sqlite3_prepare) := Pointer(sqlite3_prepare_v2);
  except
    on E: Exception do
    begin
      FreeAndNil(LibLoader);
      raise EInternalDatabase.Create('Não foi possível carregar a biblioteca do SQLite "' + aFileName + '": ' + E.Message);
    end;
  end;
end;

function ReadSchemaVersion(aConn: TSQLite3Connection; aTrans: TSQLTransaction): Integer;
var
  Query: TSQLQuery;
begin
  Query := TSQLQuery.Create(nil);
  try
    Query.DataBase := aConn;
    Query.Transaction := aTrans;
    Query.SQL.Text := 'PRAGMA user_version';
    Query.Open;
    Result := Query.Fields[0].AsInteger;
  finally
    Query.Free;
  end;
end;

procedure ReprotectPasswords(aConn: TSQLite3Connection; aTrans: TSQLTransaction);
var
  Source, Update: TSQLQuery;
begin
  Source := TSQLQuery.Create(nil);
  Update := TSQLQuery.Create(nil);
  try
    Source.DataBase := aConn;
    Source.Transaction := aTrans;
    Update.DataBase := aConn;
    Update.Transaction := aTrans;
    Source.PacketRecords := -1;
    Source.SQL.Text := 'SELECT CODCONN, PASSWORD FROM CONNECTION WHERE PASSWORD IS NOT NULL AND PASSWORD <> ''''';
    Update.SQL.Text := 'UPDATE CONNECTION SET PASSWORD = :PASSWORD WHERE CODCONN = :CODCONN';
    Source.Open;
    while not Source.EOF do
    begin
      if not IsProtectedSecret(Source.FieldByName('PASSWORD').AsString) then
      begin
        Update.ParamByName('PASSWORD').AsString :=
          ProtectSecret(DecryptLegacyPassword(Source.FieldByName('PASSWORD').AsString));
        Update.ParamByName('CODCONN').AsInteger := Source.FieldByName('CODCONN').AsInteger;
        Update.ExecSQL;
      end;
      Source.Next;
    end;
  finally
    Update.Free;
    Source.Free;
  end;
end;

procedure MigrateToVersion1(aConn: TSQLite3Connection; aTrans: TSQLTransaction);
const
  TypeNames: array[1..8] of String =
    ('MSSQL', 'Firebird', 'PostgreSQL', 'MySQL', 'MariaDB', 'SQLite3', 'Oracle', 'ODBC');
var
  i: Integer;
begin
  aConn.ExecuteDirect('CREATE TABLE IF NOT EXISTS type (codtype INTEGER PRIMARY KEY UNIQUE NOT NULL, name TEXT (40))', aTrans);
  aConn.ExecuteDirect('CREATE TABLE IF NOT EXISTS connection (codconn INTEGER PRIMARY KEY NOT NULL UNIQUE, ' +
    'name TEXT (60), host TEXT (40), port INTEGER, library TEXT, charset TEXT, user TEXT (30), ' +
    'password TEXT (100), codtype INTEGER REFERENCES type (codtype), database TEXT)', aTrans);
  aConn.ExecuteDirect('CREATE TABLE IF NOT EXISTS HISTORY (CODHIST INTEGER PRIMARY KEY AUTOINCREMENT, ' +
    'CONNNAME TEXT, SQLTEXT TEXT, EXECDATE TEXT)', aTrans);
  for i := Low(TypeNames) to High(TypeNames) do
    aConn.ExecuteDirect(Format('INSERT OR IGNORE INTO type (codtype, name) VALUES (%d, ''%s'')', [i, TypeNames[i]]), aTrans);
  ReprotectPasswords(aConn, aTrans);
end;

procedure MigrateToVersion2(aConn: TSQLite3Connection; aTrans: TSQLTransaction);
begin
  aConn.ExecuteDirect('ALTER TABLE connection ADD COLUMN groupname TEXT', aTrans);
  aConn.ExecuteDirect('ALTER TABLE connection ADD COLUMN favorite INTEGER NOT NULL DEFAULT 0', aTrans);
end;

{ Retira as senhas que as versões anteriores guardavam no histórico. }
procedure MaskHistory(aConn: TSQLite3Connection; aTrans: TSQLTransaction);
var
  Source, Update: TSQLQuery;
  Content: String;
  Found: Boolean;
begin
  Source := TSQLQuery.Create(nil);
  Update := TSQLQuery.Create(nil);
  try
    Source.DataBase := aConn;
    Source.Transaction := aTrans;
    Update.DataBase := aConn;
    Update.Transaction := aTrans;
    Source.PacketRecords := -1;
    Source.SQL.Text := 'SELECT H.CODHIST, H.SQLTEXT, C.CODTYPE FROM HISTORY H ' +
      'LEFT JOIN CONNECTION C ON C.CODCONN = H.CODCONN WHERE H.SQLTEXT IS NOT NULL';
    Update.SQL.Text := 'UPDATE HISTORY SET SQLTEXT = :SQLTEXT, CHANGED = 1 WHERE CODHIST = :CODHIST';
    Source.Open;
    while not Source.EOF do
    begin
      Content := MaskSecrets(Source.Fields[1].AsString, DBTypeOf(Source.Fields[2].AsInteger), Found);
      if Found then
      begin
        Update.ParamByName('SQLTEXT').AsString := Content;
        Update.ParamByName('CODHIST').AsLargeInt := Source.Fields[0].AsLargeInt;
        Update.ExecSQL;
      end;
      Source.Next;
    end;
  finally
    Update.Free;
    Source.Free;
  end;
end;

procedure AddSnippets(aConn: TSQLite3Connection; aTrans: TSQLTransaction);
const
  BREAK = #10;
  SNIPPETS: array[0..6, 0..2] of String = (
    ('sel', 'SELECT com filtro', 'SELECT ${colunas:*}' + BREAK + 'FROM ${tabela}' + BREAK + 'WHERE ${cursor};'),
    ('cnt', 'Contar linhas', 'SELECT COUNT(*)' + BREAK + 'FROM ${tabela};'),
    ('grp', 'Contar por grupo', 'SELECT ${coluna}, COUNT(*)' + BREAK + 'FROM ${tabela}' + BREAK + 'GROUP BY ${coluna}' + BREAK +
      'ORDER BY COUNT(*) DESC;'),
    ('ins', 'INSERT', 'INSERT INTO ${tabela} (${colunas})' + BREAK + 'VALUES (${cursor});'),
    ('upd', 'UPDATE com filtro', 'UPDATE ${tabela}' + BREAK + 'SET ${coluna} = ${valor}' + BREAK + 'WHERE ${cursor};'),
    ('del', 'DELETE com filtro', 'DELETE FROM ${tabela}' + BREAK + 'WHERE ${cursor};'),
    ('cas', 'CASE', 'CASE' + BREAK + '  WHEN ${cursor} THEN ' + BREAK + '  ELSE ' + BREAK + 'END'));
var
  Query: TSQLQuery;
  i: Integer;
begin
  Query := TSQLQuery.Create(nil);
  try
    Query.DataBase := aConn;
    Query.Transaction := aTrans;
    Query.SQL.Text := 'INSERT INTO SAVEDSQL (KIND, NAME, SCOPE, ABBREVIATION, SQLTEXT) VALUES (2, :NAME, 0, :ABBREVIATION, :SQLTEXT)';
    for i := Low(SNIPPETS) to High(SNIPPETS) do
    begin
      Query.ParamByName('ABBREVIATION').AsString := SNIPPETS[i, 0];
      Query.ParamByName('NAME').AsString := SNIPPETS[i, 1];
      Query.ParamByName('SQLTEXT').AsString := SNIPPETS[i, 2];
      Query.ExecSQL;
    end;
  finally
    Query.Free;
  end;
end;

procedure MigrateToVersion3(aConn: TSQLite3Connection; aTrans: TSQLTransaction);
const
  COLUMNS: array[0..6] of String = ('CODCONN INTEGER NOT NULL DEFAULT 0', 'SESSION TEXT',
    { As versões anteriores só registravam execuções sem erro. }
    'STATUS INTEGER NOT NULL DEFAULT 1', 'DURATIONMS INTEGER NOT NULL DEFAULT -1', 'ROWCOUNT INTEGER NOT NULL DEFAULT -1',
    'ERRORTEXT TEXT', 'CHANGED INTEGER NOT NULL DEFAULT 0');
var
  i: Integer;
begin
  for i := Low(COLUMNS) to High(COLUMNS) do
    aConn.ExecuteDirect('ALTER TABLE HISTORY ADD COLUMN ' + COLUMNS[i], aTrans);
  { A data passa a ordenar como texto. }
  aConn.ExecuteDirect('UPDATE HISTORY SET EXECDATE = SUBSTR(EXECDATE, 7, 4) || ''-'' || SUBSTR(EXECDATE, 4, 2) || ''-'' || ' +
    'SUBSTR(EXECDATE, 1, 2) || SUBSTR(EXECDATE, 11) WHERE EXECDATE LIKE ''__-__-____ %''', aTrans);
  aConn.ExecuteDirect('UPDATE HISTORY SET CODCONN = COALESCE((SELECT MIN(C.CODCONN) FROM CONNECTION C ' +
    'WHERE C.NAME = HISTORY.CONNNAME), 0)', aTrans);
  aConn.ExecuteDirect('CREATE INDEX IXHISTORYCONN ON HISTORY (CODCONN)', aTrans);
  aConn.ExecuteDirect('CREATE TABLE SAVEDSQL (CODSQL INTEGER PRIMARY KEY AUTOINCREMENT, KIND INTEGER NOT NULL, ' +
    'NAME TEXT NOT NULL, SCOPE INTEGER NOT NULL DEFAULT 0, ABBREVIATION TEXT, SQLTEXT TEXT NOT NULL)', aTrans);
  MaskHistory(aConn, aTrans);
  AddSnippets(aConn, aTrans);
end;

procedure MigrateToVersion4(aConn: TSQLite3Connection; aTrans: TSQLTransaction);
begin
  aConn.ExecuteDirect('ALTER TABLE connection ADD COLUMN tlsmode INTEGER NOT NULL DEFAULT 0', aTrans);
  aConn.ExecuteDirect('ALTER TABLE connection ADD COLUMN cafile TEXT', aTrans);
end;

procedure UpgradeSchema(aConn: TSQLite3Connection; aTrans: TSQLTransaction);
var
  Version: Integer;
begin
  Version := ReadSchemaVersion(aConn, aTrans);
  if Version > SCHEMA_VERSION then
    raise EInternalDatabase.Create('O banco interno foi criado por uma versão mais nova do ExSQL.');

  { As alterações e o novo número de versão são confirmados juntos. }
  try
    if Version < 1 then
      MigrateToVersion1(aConn, aTrans);
    if Version < 2 then
      MigrateToVersion2(aConn, aTrans);
    if Version < 3 then
      MigrateToVersion3(aConn, aTrans);
    if Version < 4 then
      MigrateToVersion4(aConn, aTrans);
    if Version < SCHEMA_VERSION then
      aConn.ExecuteDirect('PRAGMA user_version = ' + IntToStr(SCHEMA_VERSION), aTrans);
    if aTrans.Active then aTrans.Commit;
  except
    if aTrans.Active then aTrans.Rollback;
    raise;
  end;
end;

procedure OpenFile(const aFileName: String; out aConn: TSQLite3Connection; out aTrans: TSQLTransaction);
begin
  aConn := TSQLite3Connection.Create(nil);
  aTrans := TSQLTransaction.Create(nil);
  try
    aConn.CharSet := 'UTF8';
    aConn.DatabaseName := aFileName;
    aConn.Transaction := aTrans;
    aConn.Open;
    { O que for excluído não fica legível no arquivo. }
    aConn.ExecuteDirect('PRAGMA secure_delete = ON', aTrans);
    UpgradeSchema(aConn, aTrans);
  except
    FreeAndNil(aTrans);
    FreeAndNil(aConn);
    raise;
  end;
end;

procedure CopyDatabase(const aSource, aTarget: String);
var
  Source, Target: TFileStream;
begin
  Source := TFileStream.Create(aSource, fmOpenRead or fmShareDenyWrite);
  try
    Target := TFileStream.Create(aTarget, fmCreate);
    try
      Target.CopyFrom(Source, 0);
    finally
      Target.Free;
    end;
  finally
    Source.Free;
  end;
end;

procedure PrepareInternalDatabase(const aTarget, aLegacy: String);
var
  TempFile: String;
  Conn: TSQLite3Connection;
  Trans: TSQLTransaction;
begin
  if FileExists(aTarget) then Exit;

  TempFile := aTarget + '.tmp';
  SysUtils.DeleteFile(TempFile);
  try
    if FileExists(aLegacy) then
      CopyDatabase(aLegacy, TempFile);
    OpenFile(TempFile, Conn, Trans);
    try
      { Remove das páginas livres as senhas no formato antigo. }
      if Trans.Active then Trans.Commit;
      Conn.ExecuteDirect('END');
      Conn.ExecuteDirect('VACUUM');
      Conn.ExecuteDirect('BEGIN');
    finally
      Trans.Free;
      Conn.Free;
    end;
    if not RenameFile(TempFile, aTarget) then
      raise EInternalDatabase.Create('Não foi possível gravar "' + aTarget + '".');
  except
    SysUtils.DeleteFile(TempFile);
    raise;
  end;
end;

procedure OpenInternalDatabase(const aFileName: String);
begin
  CloseInternalDatabase;
  OpenFile(aFileName, MainConn, MainTrans);
end;

procedure CloseInternalDatabase;
begin
  FreeAndNil(MainTrans);
  FreeAndNil(MainConn);
end;

finalization
  CloseInternalDatabase;
  FreeAndNil(LibLoader);

end.
