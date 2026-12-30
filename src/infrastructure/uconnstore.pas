unit uconnstore;

{$mode ObjFPC}{$H+}

{ Leitura e gravação das conexões cadastradas no banco interno.
  TConnectionInfo.aPassword contém sempre o texto protegido. }

interface

uses
  Contnrs, udbtypes;

{ O chamador é dono da lista; os itens (TConnectionInfo) não são liberados com ela. }
function LoadConnectionInfos: TObjectList;
procedure InsertConnection(aInfo: TConnectionInfo);
{ Mantém a senha gravada quando aInfo.aPassword está vazio. }
procedure UpdateConnection(aInfo: TConnectionInfo);
procedure SetConnectionFavorite(aCodConn: Integer; aFavorite: Boolean);
procedure DeleteConnection(aCodConn: Integer);

implementation

uses
  SysUtils, SQLDB, uinternaldb;

function NewQuery(const aSQL: String): TSQLQuery;
begin
  Result := TSQLQuery.Create(nil);
  Result.DataBase := MainConn;
  Result.Transaction := MainTrans;
  Result.SQL.Text := aSQL;
end;

procedure ExecAndCommit(aQuery: TSQLQuery);
begin
  try
    aQuery.ExecSQL;
    MainTrans.Commit;
  except
    if MainTrans.Active then MainTrans.Rollback;
    raise;
  end;
end;

procedure SetText(aQuery: TSQLQuery; const aName, aValue: String);
begin
  if Trim(aValue) <> '' then
    aQuery.ParamByName(aName).AsString := aValue
  else
    aQuery.ParamByName(aName).Clear;
end;

procedure SetCommonParams(aQuery: TSQLQuery; aInfo: TConnectionInfo);
begin
  aQuery.ParamByName('NAME').AsString := aInfo.aName;
  aQuery.ParamByName('DATABASE').AsString := aInfo.aDatabase;
  aQuery.ParamByName('LIBRARY').AsString := aInfo.aLibrary;
  SetText(aQuery, 'HOST', aInfo.aHost);
  SetText(aQuery, 'CHARSET', aInfo.aCharset);
  SetText(aQuery, 'USER', aInfo.aUser);
  SetText(aQuery, 'GROUPNAME', aInfo.aGroup);
  aQuery.ParamByName('FAVORITE').AsInteger := Ord(aInfo.aFavorite);
  aQuery.ParamByName('TLSMODE').AsInteger := Ord(aInfo.aTLS);
  SetText(aQuery, 'CAFILE', aInfo.aCAFile);
  if aInfo.aPort > 0 then
    aQuery.ParamByName('PORT').AsInteger := aInfo.aPort
  else
    aQuery.ParamByName('PORT').Clear;
end;

{ Um valor desconhecido exige criptografia, em vez de dispensá-la. }
function TLSModeOf(aValue: Integer): TTLSMode;
begin
  Result := tlsRequire;
  if (aValue >= Ord(Low(TTLSMode))) and (aValue <= Ord(High(TTLSMode))) then
    Result := TTLSMode(aValue);
end;

function LoadConnectionInfos: TObjectList;
var
  Query: TSQLQuery;
  Info: TConnectionInfo;
begin
  Result := TObjectList.Create(False);
  Query := NewQuery('SELECT * FROM CONNECTION ORDER BY FAVORITE DESC, NAME COLLATE NOCASE, CODCONN');
  try
    Query.Open;
    while not Query.EOF do
    begin
      Info := TConnectionInfo.Create;
      Result.Add(Info);
      Info.aCodConn := Query.FieldByName('CODCONN').AsInteger;
      Info.aName := Query.FieldByName('NAME').AsString;
      Info.aDatabase := Query.FieldByName('DATABASE').AsString;
      Info.aHost := Query.FieldByName('HOST').AsString;
      Info.aPort := Query.FieldByName('PORT').AsInteger;
      Info.aLibrary := Query.FieldByName('LIBRARY').AsString;
      Info.aCharset := Query.FieldByName('CHARSET').AsString;
      Info.aUser := Query.FieldByName('USER').AsString;
      Info.aPassword := Query.FieldByName('PASSWORD').AsString;
      Info.aGroup := Query.FieldByName('GROUPNAME').AsString;
      Info.aFavorite := Query.FieldByName('FAVORITE').AsInteger <> 0;
      Info.aTLS := TLSModeOf(Query.FieldByName('TLSMODE').AsInteger);
      Info.aCAFile := Query.FieldByName('CAFILE').AsString;
      Info.aCodType := Query.FieldByName('CODTYPE').AsInteger;
      Query.Next;
    end;
  finally
    Query.Free;
  end;
end;

procedure InsertConnection(aInfo: TConnectionInfo);
var
  Query: TSQLQuery;
begin
  Query := NewQuery('INSERT INTO CONNECTION (NAME, DATABASE, HOST, PORT, LIBRARY, CHARSET, USER, PASSWORD, CODTYPE, GROUPNAME, FAVORITE, ' +
    'TLSMODE, CAFILE) ' +
    'VALUES (:NAME, :DATABASE, :HOST, :PORT, :LIBRARY, :CHARSET, :USER, :PASSWORD, :CODTYPE, :GROUPNAME, :FAVORITE, :TLSMODE, :CAFILE)');
  try
    SetCommonParams(Query, aInfo);
    SetText(Query, 'PASSWORD', aInfo.aPassword);
    Query.ParamByName('CODTYPE').AsInteger := aInfo.aCodType;
    ExecAndCommit(Query);
  finally
    Query.Free;
  end;
end;

procedure UpdateConnection(aInfo: TConnectionInfo);
var
  Query: TSQLQuery;
  PasswordClause: String;
begin
  PasswordClause := '';
  if aInfo.aPassword <> '' then
    PasswordClause := ', PASSWORD = :PASSWORD';
  Query := NewQuery('UPDATE CONNECTION SET NAME = :NAME, DATABASE = :DATABASE, HOST = :HOST, PORT = :PORT, ' +
    'LIBRARY = :LIBRARY, CHARSET = :CHARSET, USER = :USER, GROUPNAME = :GROUPNAME, FAVORITE = :FAVORITE, ' +
    'TLSMODE = :TLSMODE, CAFILE = :CAFILE' + PasswordClause + ' WHERE CODCONN = :CODCONN');
  try
    SetCommonParams(Query, aInfo);
    if PasswordClause <> '' then
      Query.ParamByName('PASSWORD').AsString := aInfo.aPassword;
    Query.ParamByName('CODCONN').AsInteger := aInfo.aCodConn;
    ExecAndCommit(Query);
  finally
    Query.Free;
  end;
end;

procedure SetConnectionFavorite(aCodConn: Integer; aFavorite: Boolean);
var
  Query: TSQLQuery;
begin
  Query := NewQuery('UPDATE CONNECTION SET FAVORITE = :FAVORITE WHERE CODCONN = :CODCONN');
  try
    Query.ParamByName('FAVORITE').AsInteger := Ord(aFavorite);
    Query.ParamByName('CODCONN').AsInteger := aCodConn;
    ExecAndCommit(Query);
  finally
    Query.Free;
  end;
end;

procedure DeleteConnection(aCodConn: Integer);
var
  Query: TSQLQuery;
begin
  Query := NewQuery('DELETE FROM CONNECTION WHERE CODCONN = :CODCONN');
  try
    Query.ParamByName('CODCONN').AsInteger := aCodConn;
    ExecAndCommit(Query);
    { O código pode ser reaproveitado: o histórico e as favoritas ficam, mas não
      passam para a próxima conexão que o receber. }
    Query.SQL.Text := 'UPDATE HISTORY SET CODCONN = 0 WHERE CODCONN = :CODCONN';
    Query.ParamByName('CODCONN').AsInteger := aCodConn;
    ExecAndCommit(Query);
    Query.SQL.Text := 'UPDATE SAVEDSQL SET SCOPE = 0 WHERE KIND = 1 AND SCOPE = :CODCONN';
    Query.ParamByName('CODCONN').AsInteger := aCodConn;
    ExecAndCommit(Query);
  finally
    Query.Free;
  end;
end;

end.
