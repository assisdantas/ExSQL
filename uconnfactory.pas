unit uconnfactory;

{$mode ObjFPC}{$H+}

{ Cria conexões SQLDB a partir dos dados cadastrados. Cada chamada devolve uma
  conexão física nova: conexões nunca são compartilhadas entre abas. }

interface

uses
  SysUtils, SQLDB, udbtypes;

type
  EClientLibrary = class(Exception);

function CreateDBConnection(aInfo: TConnectionInfo): TSQLConnection;
{ Carrega a biblioteca informada na conexão. A SQLDB mantém uma única
  biblioteca por tipo de banco em todo o processo. }
procedure LoadClientLibrary(aInfo: TConnectionInfo);
{ Impede que a biblioteca seja descarregada quando a última conexão fechar.
  Chamar depois de conectar. }
procedure HoldClientLibrary(aType: TDBType);
{ Nome de tabela ou coluna, como veio do catálogo, entre os delimitadores do banco. }
function QuoteIdentifier(aType: TDBType; const aName: String): String;

implementation

uses
  {$IFDEF WINDOWS}Windows,{$ENDIF}
  Classes, SyncObjs, DB, umssqlconn, PQConnection, uoracleconn, ODBCConn, SQLite3Conn, IBConnection,
  mysql80conn, ufirebirdconn, ucredentials;

const
  TYPE_NAMES: array[TDBType] of String =
    ('', 'MSSQLServer', 'Firebird', 'PostgreSQL', 'MySQL 8.0', 'MySQL 8.0', 'SQLite3', 'Oracle', 'ODBC');

  { Alguns drivers contam referências sem proteção entre threads. A folga evita
    que uma contagem perdida descarregue a biblioteca em uso. }
  LIBRARY_HOLDS = 16;

var
  LibraryLock: TCriticalSection;
  HeldTypes: set of TDBType;

function QuoteIdentifier(aType: TDBType; const aName: String): String;
begin
  case aType of
    dbMySQL, dbMariaDB:
      Result := '`' + StringReplace(aName, '`', '``', [rfReplaceAll]) + '`';
    dbMSSQL:
      Result := '[' + StringReplace(aName, ']', ']]', [rfReplaceAll]) + ']';
    dbODBC, dbUnknown:
      Result := aName;
    else
      Result := '"' + StringReplace(aName, '"', '""', [rfReplaceAll]) + '"';
  end;
end;

procedure PreloadLibrary(const aFileName: String);
{$IFDEF WINDOWS}
var
  Code: DWORD;
begin
  { Com o caminho completo, as dependências da biblioteca (ex.: OpenSSL) são
    procuradas na pasta dela, e não na do ExSQL. }
  if LoadLibraryExW(PWideChar(UTF8Decode(aFileName)), 0, LOAD_WITH_ALTERED_SEARCH_PATH) <> 0 then Exit;
  Code := GetLastError;
  if Code = ERROR_BAD_EXE_FORMAT then
    raise EClientLibrary.CreateFmt('A biblioteca "%s" não é de %d bits, como este ExSQL.',
      [aFileName, SizeOf(Pointer) * 8]);
  raise EClientLibrary.CreateFmt('Não foi possível carregar a biblioteca "%s": %s',
    [aFileName, Trim(SysErrorMessage(Code))]);
end;
{$ELSE}
begin
end;
{$ENDIF}

procedure LoadClientLibrary(aInfo: TConnectionInfo);
var
  Def: TConnectionDef;
  FileName, Loaded: String;
begin
  if (Trim(aInfo.aLibrary) = '') or not (aInfo.DBType in DB_WITH_CLIENT_LIBRARY) then Exit;
  FileName := Trim(aInfo.aLibrary);
  if ExtractFilePath(FileName) <> '' then
  begin
    FileName := ExpandFileName(FileName);
    if not FileExists(FileName) then
      raise EClientLibrary.CreateFmt('A biblioteca "%s" não foi encontrada.', [FileName]);
  end;

  LibraryLock.Enter;
  try
    Def := GetConnectionDef(TYPE_NAMES[aInfo.DBType]);
    Loaded := Def.LoadedLibraryName;
    if (Loaded <> '') and (aInfo.DBType in HeldTypes) then
    begin
      if not SameText(Loaded, FileName) then
        raise EClientLibrary.CreateFmt('O ExSQL já está usando a biblioteca "%s" para este tipo de banco. ' +
          'Reinicie o ExSQL para usar "%s".', [Loaded, FileName]);
      Exit;
    end;
    PreloadLibrary(FileName);
    Def.LoadFunction()(FileName);
  finally
    LibraryLock.Leave;
  end;
  HoldClientLibrary(aInfo.DBType);
end;

procedure HoldClientLibrary(aType: TDBType);
var
  Def: TConnectionDef;
  i: Integer;
begin
  if not (aType in DB_WITH_CLIENT_LIBRARY) then Exit;
  LibraryLock.Enter;
  try
    if aType in HeldTypes then Exit;
    Def := GetConnectionDef(TYPE_NAMES[aType]);
    if Def.LoadedLibraryName = '' then Exit;
    for i := 1 to LIBRARY_HOLDS do
      Def.LoadFunction()(Def.LoadedLibraryName);
    Include(HeldTypes, aType);
    { MySQL e MariaDB usam o mesmo driver. }
    if aType in [dbMySQL, dbMariaDB] then
      HeldTypes := HeldTypes + [dbMySQL, dbMariaDB];
  finally
    LibraryLock.Leave;
  end;
end;

const
  DB_NAMES: array[TDBType] of String = ('', 'SQLServer', 'Firebird', 'PostgreSQL', 'MySQL', 'MariaDB', 'SQLite',
    'Oracle', 'ODBC');

type
  { INTEGER no SQLite tem até 64 bits, mas o driver o lê como 32 e corta o valor. }
  TSQLite3Int64Connection = class(TSQLite3Connection)
  protected
    procedure AddFieldDefs(aCursor: TSQLCursor; aFieldDefs: TFieldDefs); override;
  end;

procedure TSQLite3Int64Connection.AddFieldDefs(aCursor: TSQLCursor; aFieldDefs: TFieldDefs);
var
  i: Integer;
begin
  inherited AddFieldDefs(aCursor, aFieldDefs);
  for i := 0 to aFieldDefs.Count - 1 do
    if aFieldDefs[i].DataType in [ftInteger, ftAutoInc] then
      aFieldDefs[i].DataType := ftLargeint;
end;

{ Aceita o nome de um DSN ou uma lista "chave=valor;chave=valor". }
procedure ConfigureODBC(aConn: TODBCConnection; const aDatabase: String);
var
  Parts: TStringList;
  i: Integer;
begin
  if Pos('=', aDatabase) = 0 then
  begin
    aConn.DatabaseName := aDatabase;
    Exit;
  end;
  Parts := TStringList.Create;
  try
    Parts.StrictDelimiter := True;
    Parts.Delimiter := ';';
    Parts.DelimitedText := aDatabase;
    for i := 0 to Parts.Count - 1 do
      if SameText(Trim(Parts.Names[i]), 'DRIVER') then
        aConn.Driver := StringReplace(StringReplace(Trim(Parts.ValueFromIndex[i]), '{', '', []), '}', '', [])
      else if SameText(Trim(Parts.Names[i]), 'DSN') then
        aConn.DatabaseName := Trim(Parts.ValueFromIndex[i])
      else if Trim(Parts[i]) <> '' then
        aConn.Params.Add(Trim(Parts[i]));
  finally
    Parts.Free;
  end;
end;

{ Pede ao driver a criptografia escolhida. TDBSession confere o resultado. }
procedure ConfigureTLS(aConn: TSQLConnection; aInfo: TConnectionInfo);
const
  PG_MODES: array[TTLSMode] of String = ('', 'disable', 'require', 'verify-full');
  { Valores de mysql_ssl_mode. }
  MYSQL_MODES: array[TTLSMode] of String = ('', '1', '3', '5');
begin
  if aInfo.aTLS = tlsDefault then Exit;
  if not (aInfo.aTLS in TLSModesOf(aInfo.DBType)) then
    raise Exception.Create('O driver deste banco não oferece a opção de criptografia escolhida.');
  if (aInfo.aTLS = tlsVerify) and not FileExists(aInfo.aCAFile) then
    raise Exception.CreateFmt('O certificado da autoridade "%s" não foi encontrado.', [aInfo.aCAFile]);
  case aInfo.DBType of
    dbPostgres:
      begin
        aConn.Params.Add('sslmode=' + PG_MODES[aInfo.aTLS]);
        if aInfo.aTLS = tlsVerify then
          aConn.Params.Add('sslrootcert=''' + StringReplace(StringReplace(aInfo.aCAFile, '\', '\\', [rfReplaceAll]),
            '''', '\''', [rfReplaceAll]) + '''');
      end;
    dbMySQL, dbMariaDB:
      begin
        aConn.Params.Add('MYSQL_OPT_SSL_MODE=' + MYSQL_MODES[aInfo.aTLS]);
        if aInfo.aTLS = tlsVerify then
          aConn.Params.Add('MYSQL_OPT_SSL_CA=' + aInfo.aCAFile);
      end;
    dbFirebird:
      if aInfo.aTLS = tlsDisable then
        TFirebirdConnection(aConn).ClientConfig := 'WireCrypt=Disabled'
      else
        TFirebirdConnection(aConn).ClientConfig := 'WireCrypt=Required';
  end;
end;

function CreateDBConnection(aInfo: TConnectionInfo): TSQLConnection;
var
  Password, Host, Charset: String;
begin
  { Lida antes de criar o objeto: se a senha não puder ser lida, nada fica pela metade. }
  Password := UnprotectSecret(aInfo.aPassword);
  LoadClientLibrary(aInfo);

  Host := aInfo.aHost;
  Charset := aInfo.aCharset;
  case aInfo.DBType of
    dbMSSQL: Result := TMSSQLTypedConnection.Create(nil);
    dbFirebird: Result := TFirebirdConnection.Create(nil);
    dbPostgres: Result := TPQConnection.Create(nil);
    dbMySQL, dbMariaDB: Result := TMySQL80Connection.Create(nil);
    dbSQLite3: Result := TSQLite3Int64Connection.Create(nil);
    dbOracle: Result := TOracleTextConnection.Create(nil);
    dbODBC: Result := TODBCConnection.Create(nil);
    else
      raise Exception.Create('Tipo de conexão não suportado.');
  end;

  try
    { O SQLDB põe este nome no início das mensagens de erro. }
    Result.Name := DB_NAMES[aInfo.DBType];
    Result.DatabaseName := aInfo.aDatabase;
    case aInfo.DBType of
      dbMSSQL, dbOracle:
        begin
          { Estes drivers recebem a porta junto do servidor. }
          if aInfo.aPort > 0 then
            Host := Host + ':' + IntToStr(aInfo.aPort);
          { Sem isto, o cliente Oracle usa o idioma do Windows e troca acentos. }
          if aInfo.DBType = dbOracle then Charset := 'UTF8';
        end;
      dbFirebird:
        begin
          TIBConnection(Result).Port := aInfo.aPort;
          if Charset = '' then Charset := 'UTF8';
        end;
      dbPostgres:
        begin
          if aInfo.aPort > 0 then
            Result.Params.Add('port=' + IntToStr(aInfo.aPort));
          Result.Params.Add('connect_timeout=15');
          if Charset = '' then Charset := 'UTF8';
        end;
      dbMySQL, dbMariaDB:
        begin
          if aInfo.aPort > 0 then
            TMySQL80Connection(Result).Port := aInfo.aPort;
          if Charset = '' then Charset := 'utf8mb4';
        end;
      dbODBC:
        begin
          Result.DatabaseName := '';
          ConfigureODBC(TODBCConnection(Result), aInfo.aDatabase);
        end;
    end;
    if aInfo.DBType <> dbSQLite3 then
    begin
      Result.HostName := Host;
      Result.UserName := aInfo.aUser;
      Result.Password := Password;
    end;
    if (Charset <> '') and not (aInfo.DBType = dbODBC) then
      Result.CharSet := Charset;
    ConfigureTLS(Result, aInfo);
  except
    Result.Free;
    raise;
  end;
end;

initialization
  LibraryLock := TCriticalSection.Create;

finalization
  LibraryLock.Free;

end.
