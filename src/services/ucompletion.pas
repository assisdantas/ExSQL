unit ucompletion;

{$mode ObjFPC}{$H+}

{ Sugestões do autocompletar conforme a posição no comando. Usa apenas o que já
  está em memória e pede ao serviço de metadados o que faltar. }

interface

uses
  Classes, udbtypes, umetadata;

{ aStart é a posição (1..n) onde começa o prefixo digitado. aService pode ser nil. }
procedure BuildCompletion(const aText: String; aStart: Integer; const aPrefix: String; aType: TDBType;
  aService: TMetadataService; aKeywords, aResult: TStrings);

implementation

uses
  SysUtils, StrUtils, Contnrs, usqltext, uconnfactory, ucatalog;

{ Delimita só os nomes que o banco não aceitaria como foram escritos. }
function DisplayName(aType: TDBType; const aName: String): String;
var
  i: Integer;
  Simple: Boolean;
begin
  Simple := (aName <> '') and (aName[1] in ['A'..'Z', 'a'..'z', '_']);
  for i := 1 to Length(aName) do
    case aName[i] of
      'A'..'Z': if aType = dbPostgres then Simple := False;
      'a'..'z': if aType in [dbFirebird, dbOracle] then Simple := False;
      '0'..'9', '_', '$': ;
      else Simple := False;
    end;
  if Simple then
    Result := aName
  else
    Result := QuoteIdentifier(aType, aName);
end;

function Unquote(const aText: String): String;
begin
  Result := aText;
  if (Length(Result) > 1) and (Result[1] in ['"', '`', '[']) then
    Result := Copy(Result, 2, Length(Result) - 2);
end;

procedure BuildCompletion(const aText: String; aStart: Integer; const aPrefix: String; aType: TDBType;
  aService: TMetadataService; aKeywords, aResult: TStrings);
var
  Items: TSQLStatements;
  Tokens: TSQLTokens;
  Found: TStringList;
  Aliases: TStringList;        // apelido=tabela
  Current, First, Last, i, Offset: Integer;
  Qualifier: String;

  procedure Add(const aName: String; aIsObject: Boolean);
  begin
    if not StartsText(aPrefix, aName) then Exit;
    if aIsObject then
      Found.Add(DisplayName(aType, aName))
    else
      Found.Add(aName);
  end;

  procedure AddItems(aKind: TCatalogKind; const aSchema, aParent: String);
  var
    List: TObjectList;
    j: Integer;
  begin
    if not Assigned(aService) then Exit;
    List := aService.Items(aKind, aSchema, aParent);
    if not Assigned(List) then
      aService.Request(aKind, aSchema, aParent)
    else
      for j := 0 to List.Count - 1 do
        Add(TCatalogItem(List[j]).Name, True);
  end;

  { aRelation no formato schema#31tabela. }
  procedure AddColumns(const aRelation: String);
  begin
    AddItems(ckColumn, Copy(aRelation, 1, Pos(#31, aRelation) - 1), Copy(aRelation, Pos(#31, aRelation) + 1, MaxInt));
  end;

  procedure AddRelations(const aSchema: String);
  begin
    AddItems(ckRelation, aSchema, '');
  end;

  procedure AddDefaultRelations;
  begin
    if Assigned(aService) then AddRelations(aService.DefaultSchema);
  end;

  procedure AddSchemas;
  begin
    if Assigned(aService) and HasSchemas(aType) then AddItems(ckSchema, '', '');
  end;

  function RelationKey(const aSchema, aName: String): String;
  var
    Item: TCatalogItem;
    Schema: String;
  begin
    Result := '';
    if not Assigned(aService) then Exit;
    Schema := '';
    if aSchema <> '' then
    begin
      Schema := aService.FindSchema(aSchema);
      if Schema = '' then Exit;
      { Outros schemas são lidos só quando citados. }
      aService.Request(ckRelation, Schema, '');
    end;
    Item := aService.FindRelation(Schema, aName);
    if Assigned(Item) then
      { O separador precisa existir mesmo sem schema. }
      Result := Item.Schema + #31 + Item.Name;
  end;

  { Reconhece "tabela", "schema.tabela" e um apelido opcional após FROM, JOIN,
    UPDATE, INTO e vírgulas do FROM. }
  procedure CollectAliases;
  var
    j: Integer;
    InFrom: Boolean;
    Name, Schema, Table: String;
  begin
    if not Assigned(aService) then Exit;
    InFrom := False;
    j := 0;
    while j < High(Tokens) do
    begin
      if Tokens[j].Kind = tkWord then
      begin
        if AnsiMatchStr(Tokens[j].Text, ['FROM', 'JOIN', 'UPDATE', 'INTO']) then
          InFrom := True
        else
          InFrom := InFrom and not AnsiMatchStr(Tokens[j].Text, ['WHERE', 'GROUP', 'ORDER', 'SET', 'SELECT', 'ON']);
      end;
      if not (InFrom and (AnsiMatchStr(Tokens[j].Text, ['FROM', 'JOIN', 'UPDATE', 'INTO', ',']))) then
      begin
        Inc(j);
        Continue;
      end;
      Inc(j);
      if not (Tokens[j].Kind in [tkWord, tkQuoted]) then Continue;
      Schema := '';
      Name := Unquote(Tokens[j].Text);
      while (j + 2 <= High(Tokens)) and (Tokens[j + 1].Text = '.') do
      begin
        Inc(j, 2);
        Schema := Name;
        Name := Unquote(Tokens[j].Text);
      end;
      Table := RelationKey(Schema, Name);
      if Table = '' then Continue;
      Aliases.Values[UpperCase(Name)] := Table;
      if (j < High(Tokens)) and (Tokens[j + 1].Text = 'AS') then Inc(j);
      if (j < High(Tokens)) and (Tokens[j + 1].Kind in [tkWord, tkQuoted]) and
         not AnsiMatchStr(Tokens[j + 1].Text, ['WHERE', 'JOIN', 'INNER', 'LEFT', 'RIGHT', 'FULL', 'CROSS', 'NATURAL',
           'ON', 'USING', 'GROUP', 'ORDER', 'SET', 'VALUES', 'SELECT', 'LIMIT', 'UNION', 'HAVING']) then
      begin
        Inc(j);
        Aliases.Values[UpperCase(Unquote(Tokens[j].Text))] := Table;
      end;
    end;
  end;

begin
  aResult.Clear;
  Items := SplitSQL(aText, aType);
  Current := StatementAt(Items, aStart);
  Tokens := nil;
  Offset := 0;
  if Current >= 0 then
  begin
    Tokens := TokenizeSQL(Items[Current].Text, aType);
    Offset := Items[Current].Start - 1;
  end;

  { Último elemento antes do prefixo; -1 no início do comando. }
  First := aStart - Offset;
  Last := -1;
  for i := 0 to High(Tokens) do
  begin
    if (Tokens[i].Kind in [tkQuoted, tkUnterminated]) and (Tokens[i].Text[1] = '''') and
       (First > Tokens[i].Start) and (First <= Tokens[i].Stop) then
      Exit; // dentro de um texto não há o que sugerir
    if Tokens[i].Stop < First then Last := i;
  end;

  Found := TStringList.Create;
  Aliases := TStringList.Create;
  try
    Found.Sorted := True;
    Found.Duplicates := dupIgnore;
    CollectAliases;

    if (Last >= 1) and (Tokens[Last].Text = '.') then
    begin
      Qualifier := Unquote(Tokens[Last - 1].Text);
      if Aliases.IndexOfName(UpperCase(Qualifier)) >= 0 then
        AddColumns(Aliases.Values[UpperCase(Qualifier)])
      else if RelationKey('', Qualifier) <> '' then
        AddColumns(RelationKey('', Qualifier))
      else if Assigned(aService) and (aService.FindSchema(Qualifier) <> '') then
        AddRelations(aService.FindSchema(Qualifier));
    end
    else if (Last >= 0) and (Tokens[Last].Kind = tkWord) and
      AnsiMatchStr(Tokens[Last].Text, ['FROM', 'JOIN', 'INTO', 'UPDATE', 'TABLE']) then
    begin
      AddDefaultRelations;
      AddSchemas;
    end
    else
    begin
      for i := 0 to aKeywords.Count - 1 do
        Add(aKeywords[i], False);
      AddDefaultRelations;
      for i := 0 to Aliases.Count - 1 do
        AddColumns(Aliases.ValueFromIndex[i]);
    end;
    aResult.Assign(Found);
  finally
    Aliases.Free;
    Found.Free;
  end;
end;

end.
