unit usavedsql;

{$mode ObjFPC}{$H+}

{ Consultas favoritas e snippets, no banco interno. }

interface

uses
  Contnrs;

type
  TSavedKind = (skFavorite = 1, skSnippet = 2);

  TSavedSQL = class
  public
    Code: Int64;              // 0 = ainda não gravado
    Kind: TSavedKind;
    Name: String;
    { Favorita: código da conexão. Snippet: tipo do banco. 0 = todos. }
    Scope: Integer;
    Abbreviation: String;     // só snippets
    SQL: String;
    function Clone: TSavedSQL;
  end;

{ aScope <> 0 traz os itens desse escopo e os que valem para todos. O chamador é
  dono da lista. }
function LoadSavedSQL(aKind: TSavedKind; aScope: Integer = 0): TObjectList;
{ Inclui ou altera; valida nome, texto e abreviação repetida. }
procedure SaveSavedSQL(aItem: TSavedSQL);
procedure DeleteSavedSQL(aCode: Int64);
{ Snippet com a abreviação, ou nil; prefere o específico do banco. O chamador é dono. }
function FindSnippet(const aAbbreviation: String; aDBType: Integer): TSavedSQL;

implementation

uses
  SysUtils, SQLDB, uinternaldb;

function TSavedSQL.Clone: TSavedSQL;
begin
  Result := TSavedSQL.Create;
  Result.Code := Code;
  Result.Kind := Kind;
  Result.Name := Name;
  Result.Scope := Scope;
  Result.Abbreviation := Abbreviation;
  Result.SQL := SQL;
end;

function NewQuery(const aSQL: String): TSQLQuery;
begin
  Result := TSQLQuery.Create(nil);
  Result.DataBase := MainConn;
  Result.Transaction := MainTrans;
  Result.PacketRecords := -1;
  Result.SQL.Text := aSQL;
end;

function LoadSavedSQL(aKind: TSavedKind; aScope: Integer): TObjectList;
var
  Query: TSQLQuery;
  Item: TSavedSQL;
  Condition: String;
begin
  Result := TObjectList.Create(True);
  Condition := '';
  if aScope <> 0 then Condition := ' AND SCOPE IN (0, :SCOPE)';
  Query := NewQuery('SELECT CODSQL, NAME, SCOPE, ABBREVIATION, SQLTEXT FROM SAVEDSQL WHERE KIND = :KIND' + Condition +
    ' ORDER BY NAME COLLATE NOCASE, CODSQL');
  try
    try
      Query.ParamByName('KIND').AsInteger := Ord(aKind);
      if aScope <> 0 then Query.ParamByName('SCOPE').AsInteger := aScope;
      Query.Open;
      while not Query.EOF do
      begin
        Item := TSavedSQL.Create;
        Result.Add(Item);
        Item.Code := Query.FieldByName('CODSQL').AsLargeInt;
        Item.Kind := aKind;
        Item.Name := Query.FieldByName('NAME').AsString;
        Item.Scope := Query.FieldByName('SCOPE').AsInteger;
        Item.Abbreviation := Query.FieldByName('ABBREVIATION').AsString;
        Item.SQL := Query.FieldByName('SQLTEXT').AsString;
        Query.Next;
      end;
    finally
      Query.Free;
    end;
  except
    Result.Free;
    raise;
  end;
end;

procedure CheckItem(aItem: TSavedSQL);
var
  Items: TObjectList;
  Other: TSavedSQL;
  i: Integer;
begin
  if Trim(aItem.Name) = '' then raise Exception.Create('Informe um nome.');
  if Trim(aItem.SQL) = '' then raise Exception.Create('Informe o texto SQL.');
  if aItem.Abbreviation = '' then Exit;
  for i := 1 to Length(aItem.Abbreviation) do
    if not (aItem.Abbreviation[i] in ['A'..'Z', 'a'..'z', '0'..'9', '_']) then
      raise Exception.Create('A abreviação aceita apenas letras sem acento, números e "_".');
  Items := LoadSavedSQL(aItem.Kind);
  try
    for i := 0 to Items.Count - 1 do
    begin
      Other := TSavedSQL(Items[i]);
      if (Other.Code <> aItem.Code) and (Other.Scope = aItem.Scope) and SameText(Other.Abbreviation, aItem.Abbreviation) then
        raise Exception.CreateFmt('A abreviação "%s" já é usada por "%s".', [aItem.Abbreviation, Other.Name]);
    end;
  finally
    Items.Free;
  end;
end;

procedure SaveSavedSQL(aItem: TSavedSQL);
var
  Query: TSQLQuery;
begin
  CheckItem(aItem);
  if aItem.Code = 0 then
    Query := NewQuery('INSERT INTO SAVEDSQL (KIND, NAME, SCOPE, ABBREVIATION, SQLTEXT) ' +
      'VALUES (:KIND, :NAME, :SCOPE, :ABBREVIATION, :SQLTEXT)')
  else
    Query := NewQuery('UPDATE SAVEDSQL SET KIND = :KIND, NAME = :NAME, SCOPE = :SCOPE, ABBREVIATION = :ABBREVIATION, ' +
      'SQLTEXT = :SQLTEXT WHERE CODSQL = :CODSQL');
  try
    Query.ParamByName('KIND').AsInteger := Ord(aItem.Kind);
    Query.ParamByName('NAME').AsString := Trim(aItem.Name);
    Query.ParamByName('SCOPE').AsInteger := aItem.Scope;
    Query.ParamByName('ABBREVIATION').AsString := aItem.Abbreviation;
    Query.ParamByName('SQLTEXT').AsString := aItem.SQL;
    if aItem.Code <> 0 then Query.ParamByName('CODSQL').AsLargeInt := aItem.Code;
    Query.ExecSQL;
    if aItem.Code = 0 then aItem.Code := MainConn.GetInsertID;
    MainTrans.CommitRetaining;
  finally
    Query.Free;
  end;
end;

procedure DeleteSavedSQL(aCode: Int64);
var
  Query: TSQLQuery;
begin
  Query := NewQuery('DELETE FROM SAVEDSQL WHERE CODSQL = :CODSQL');
  try
    Query.ParamByName('CODSQL').AsLargeInt := aCode;
    Query.ExecSQL;
    MainTrans.CommitRetaining;
  finally
    Query.Free;
  end;
end;

function FindSnippet(const aAbbreviation: String; aDBType: Integer): TSavedSQL;
var
  Items: TObjectList;
  Item, Found: TSavedSQL;
  i: Integer;
begin
  Result := nil;
  if aAbbreviation = '' then Exit;
  Items := LoadSavedSQL(skSnippet, aDBType);
  try
    Found := nil;
    for i := 0 to Items.Count - 1 do
    begin
      Item := TSavedSQL(Items[i]);
      if not SameText(Item.Abbreviation, aAbbreviation) then Continue;
      { Sem banco conhecido, só valem os snippets gerais. }
      if (Item.Scope <> 0) and (Item.Scope <> aDBType) then Continue;
      if not Assigned(Found) or (Item.Scope <> 0) then Found := Item;
    end;
    if Assigned(Found) then Result := Found.Clone;
  finally
    Items.Free;
  end;
end;

end.
