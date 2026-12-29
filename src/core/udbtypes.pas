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

  TConnectionInfo = class
  public
    aCodConn, aCodType, aPort: Integer;
    { aPassword guarda sempre o texto protegido. }
    aName, aHost, aDatabase, aLibrary, aCharset, aUser, aPassword, aGroup: String;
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

implementation

function DBTypeOf(aCodType: Integer): TDBType;
begin
  if (aCodType >= Ord(dbMSSQL)) and (aCodType <= Ord(dbODBC)) then
    Result := TDBType(aCodType)
  else
    Result := dbUnknown;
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
  Result.aFavorite := aFavorite;
end;

end.
