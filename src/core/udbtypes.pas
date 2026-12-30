unit udbtypes;

{$mode ObjFPC}{$H+}

{ Tipos comuns a toda a aplicação: bancos suportados e dados de uma conexão. }

interface

type
  { Os valores são gravados em connection.codtype; não renumerar. }
  TDBType = (
    dbUnknown = 0,
    dbMSSQL = 1,
    dbFirebird = 2,
    dbPostgres = 3,
    dbMySQL = 4,
    dbMariaDB = 5,
    dbSQLite3 = 6,
    dbOracle = 7,
    dbODBC = 8
  );

  { Gravados em connection.tlsmode; não renumerar. }
  TTLSMode = (
    tlsDefault = 0,    // o que a biblioteca cliente e o servidor combinarem
    tlsDisable = 1,
    tlsRequire = 2,    // cifra, sem conferir a identidade do servidor
    tlsVerify = 3      // cifra e confere o certificado e o nome do servidor
  );
  TTLSModes = set of TTLSMode;

  TConnectionInfo = class
  public
    aCodConn, aCodType, aPort: Integer;
    { aPassword guarda sempre o texto protegido. }
    aName, aHost, aDatabase, aLibrary, aCharset, aUser, aPassword, aGroup: String;
    aTLS: TTLSMode;
    aCAFile: String;    // certificado da autoridade, em PEM; exigido por tlsVerify
    aFavorite: Boolean;
    function DBType: TDBType;
    function Clone: TConnectionInfo;
  end;

const
  { Bancos cuja biblioteca cliente pode ser informada na conexão. O SQLite usa
    a que acompanha o ExSQL; o ODBC usa o gerenciador do sistema. }
  DB_WITH_CLIENT_LIBRARY = [dbMSSQL, dbFirebird, dbPostgres, dbMySQL, dbMariaDB, dbOracle];

const
  DB_TYPE_NAMES: array[TDBType] of String = ('', 'SQL Server', 'Firebird', 'PostgreSQL', 'MySQL', 'MariaDB', 'SQLite', 'Oracle', 'ODBC');

function DBTypeOf(aCodType: Integer): TDBType;
{ Opções de criptografia que o driver oferece; vazio se nenhuma. }
function TLSModesOf(aType: TDBType): TTLSModes;

implementation

function DBTypeOf(aCodType: Integer): TDBType;
begin
  if (aCodType >= Ord(dbMSSQL)) and (aCodType <= Ord(dbODBC)) then
    Result := TDBType(aCodType)
  else
    Result := dbUnknown;
end;

function TLSModesOf(aType: TDBType): TTLSModes;
begin
  case aType of
    dbPostgres, dbMySQL, dbMariaDB: Result := [tlsDefault..tlsVerify];
    { O protocolo do Firebird cifra a conexão sem usar certificados. }
    dbFirebird: Result := [tlsDefault..tlsRequire];
    else Result := [];
  end;
end;

function TConnectionInfo.DBType: TDBType;
begin
  Result := DBTypeOf(aCodType);
end;

function TConnectionInfo.Clone: TConnectionInfo;
begin
  Result := TConnectionInfo.Create;
  Result.aCodConn := aCodConn;
  Result.aCodType := aCodType;
  Result.aPort := aPort;
  Result.aName := aName;
  Result.aHost := aHost;
  Result.aDatabase := aDatabase;
  Result.aLibrary := aLibrary;
  Result.aCharset := aCharset;
  Result.aUser := aUser;
  Result.aPassword := aPassword;
  Result.aGroup := aGroup;
  Result.aTLS := aTLS;
  Result.aCAFile := aCAFile;
  Result.aFavorite := aFavorite;
end;

end.
