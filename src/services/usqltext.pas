unit usqltext;

{$mode ObjFPC}{$H+}

{ Análise léxica mínima de SQL: ignora comentários e não confunde textos entre
  aspas com palavras-chave. Não conhece o escape por barra invertida do MySQL. }

interface

type
  TSQLTokenKind = (tkWord, tkQuoted, tkSymbol, tkUnterminated);

  TSQLToken = record
    Kind: TSQLTokenKind;
    Text: String;      // palavras em maiúsculas
    Start: Integer;    // posição do primeiro caractere
    Stop: Integer;     // posição do último caractere
    Depth: Integer;    // nível de parênteses
  end;
  TSQLTokens = array of TSQLToken;

function TokenizeSQL(const aSQL: String): TSQLTokens;
function IsSelectSQL(const aSQL: String): Boolean;
{ True somente quando é seguro supor que o comando apenas lê dados. Na dúvida
  (ex.: função desconhecida, que pode gravar), devolve False. }
function IsPlainRead(const aSQL: String): Boolean;
function IsCommitCommand(const aSQL: String): Boolean;
function IsRollbackCommand(const aSQL: String): Boolean;
function GetLastStatement(const aScript: String): String;
{ Ordena pela posição da coluna (1..n), preservando subconsultas e cláusulas
  posteriores ao ORDER BY, como LIMIT e FETCH. }
function BuildSortedSQL(const aSQL: String; aColumn: Integer; const aDirection: String): String;
{ 'ASC' ou 'DESC' se aSQL já ordena somente por essa coluna; senão, ''. }
function GetSortDirection(const aSQL: String; aColumn: Integer; const aFieldName: String): String;

implementation

uses
  SysUtils, StrUtils;

const
  { Cláusulas que podem vir depois do ORDER BY, entre os bancos suportados. }
  TAIL_CLAUSES: array[0..5] of String = ('LIMIT', 'OFFSET', 'FETCH', 'FOR', 'OPTION', 'ROWS');

  WRITE_WORDS: array[0..11] of String = ('INTO', 'FOR', 'INSERT', 'UPDATE', 'DELETE', 'MERGE',
    'LOCK', 'EXEC', 'EXECUTE', 'CALL', 'NEXTVAL', 'NEXT');

  { Palavras que podem preceder "(" sem indicar uma função que grave dados. }
  SAFE_BEFORE_PAREN: array[0..69] of String = (
    'SELECT', 'DISTINCT', 'ALL', 'ANY', 'SOME', 'FROM', 'JOIN', 'ON', 'USING', 'WHERE', 'AND', 'OR',
    'NOT', 'IN', 'EXISTS', 'BETWEEN', 'LIKE', 'AS', 'BY', 'HAVING', 'OVER', 'VALUES', 'UNION',
    'EXCEPT', 'INTERSECT', 'MINUS', 'WHEN', 'THEN', 'ELSE', 'CASE', 'LIMIT', 'OFFSET', 'TOP',
    'COUNT', 'SUM', 'MIN', 'MAX', 'AVG', 'COALESCE', 'NULLIF', 'NVL', 'ISNULL', 'IFNULL', 'CAST',
    'CONVERT', 'UPPER', 'LOWER', 'TRIM', 'LTRIM', 'RTRIM', 'SUBSTR', 'SUBSTRING', 'LENGTH', 'LEN',
    'REPLACE', 'ROUND', 'ABS', 'FLOOR', 'TO_CHAR', 'TO_DATE', 'EXTRACT', 'CONCAT', 'ROW_NUMBER',
    'RANK', 'CHAR', 'VARCHAR', 'DECIMAL', 'NUMERIC', 'TRUNC', 'WITH');

function TokenizeSQL(const aSQL: String): TSQLTokens;
var
  i, Len, Start, Depth, Count: Integer;

  procedure Add(aKind: TSQLTokenKind; aStop: Integer);
  begin
    if Count = Length(Result) then
      SetLength(Result, Count * 2 + 16);
    Result[Count].Kind := aKind;
    Result[Count].Start := Start;
    Result[Count].Stop := aStop;
    Result[Count].Depth := Depth;
    Result[Count].Text := Copy(aSQL, Start, aStop - Start + 1);
    if aKind = tkWord then
      Result[Count].Text := UpperCase(Result[Count].Text);
    Inc(Count);
  end;

  procedure ReadQuoted(aClose: Char);
  begin
    Inc(i);
    while i <= Len do
    begin
      if aSQL[i] = aClose then
      begin
        if (i < Len) and (aSQL[i + 1] = aClose) then
          Inc(i)
        else
        begin
          Add(tkQuoted, i);
          Inc(i);
          Exit;
        end;
      end;
      Inc(i);
    end;
    Add(tkUnterminated, Len);
  end;

begin
  Result := nil;
  Count := 0;
  Depth := 0;
  Len := Length(aSQL);
  i := 1;
  while i <= Len do
  begin
    Start := i;
    case aSQL[i] of
      #0..' ':
        Inc(i);
      '''': ReadQuoted('''');
      '"': ReadQuoted('"');
      '`': ReadQuoted('`');
      '[': ReadQuoted(']');
      'A'..'Z', 'a'..'z', '_', #128..#255:
        begin
          while (i <= Len) and (aSQL[i] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '$', '#', #128..#255]) do
            Inc(i);
          Add(tkWord, i - 1);
        end;
      '0'..'9':
        begin
          while (i <= Len) and (aSQL[i] in ['0'..'9', '.']) do
            Inc(i);
          Add(tkSymbol, i - 1);
        end;
      else
        if (Copy(aSQL, i, 2) = '--') then
          while (i <= Len) and not (aSQL[i] in [#10, #13]) do
            Inc(i)
        else if (Copy(aSQL, i, 2) = '/*') then
        begin
          i := PosEx('*/', aSQL, i + 2);
          if i = 0 then
          begin
            Add(tkUnterminated, Len);
            i := Len + 1;
          end
          else
            Inc(i, 2);
        end
        else
        begin
          if aSQL[i] = ')' then Dec(Depth);
          Add(tkSymbol, i);
          if aSQL[i] = '(' then Inc(Depth);
          Inc(i);
        end;
    end;
  end;
  SetLength(Result, Count);
end;

function IsWord(const aToken: TSQLToken; const aText: String): Boolean;
begin
  Result := (aToken.Kind = tkWord) and (aToken.Text = aText);
end;

function IsSelectSQL(const aSQL: String): Boolean;
var
  Tokens: TSQLTokens;
begin
  Tokens := TokenizeSQL(aSQL);
  Result := (Length(Tokens) > 0) and (IsWord(Tokens[0], 'SELECT') or IsWord(Tokens[0], 'WITH'));
end;

function IsPlainRead(const aSQL: String): Boolean;
var
  Tokens: TSQLTokens;
  i: Integer;
begin
  Result := False;
  Tokens := TokenizeSQL(aSQL);
  if (Length(Tokens) = 0) or not (IsWord(Tokens[0], 'SELECT') or IsWord(Tokens[0], 'WITH')) then Exit;

  for i := 0 to High(Tokens) do
  begin
    if Tokens[i].Kind = tkUnterminated then Exit;
    if (Tokens[i].Kind = tkWord) and AnsiMatchStr(Tokens[i].Text, WRITE_WORDS) then Exit;
    if (Tokens[i].Text = ';') and (i < High(Tokens)) then Exit;
    if (i > 0) and (Tokens[i].Text = '(') then
    begin
      if Tokens[i - 1].Kind = tkQuoted then Exit;
      if (Tokens[i - 1].Kind = tkWord) and not AnsiMatchStr(Tokens[i - 1].Text, SAFE_BEFORE_PAREN) then Exit;
      { schema.funcao(...) nunca é uma função nativa conhecida }
      if (i > 1) and (Tokens[i - 1].Kind = tkWord) and (Tokens[i - 2].Text = '.') then Exit;
    end;
  end;
  Result := True;
end;

function IsTransactionCommand(const aSQL, aCommand: String): Boolean;
var
  Tokens: TSQLTokens;
  Count: Integer;
begin
  Tokens := TokenizeSQL(aSQL);
  Count := Length(Tokens);
  while (Count > 0) and (Tokens[Count - 1].Text = ';') do
    Dec(Count);
  Result := (Count in [1, 2]) and IsWord(Tokens[0], aCommand) and
    ((Count = 1) or IsWord(Tokens[1], 'WORK') or IsWord(Tokens[1], 'TRANSACTION') or IsWord(Tokens[1], 'TRAN'));
end;

function IsCommitCommand(const aSQL: String): Boolean;
begin
  Result := IsTransactionCommand(aSQL, 'COMMIT');
end;

function IsRollbackCommand(const aSQL: String): Boolean;
begin
  Result := IsTransactionCommand(aSQL, 'ROLLBACK');
end;

function GetLastStatement(const aScript: String): String;
var
  Tokens: TSQLTokens;
  First, Last: Integer;
begin
  Result := '';
  Tokens := TokenizeSQL(aScript);
  Last := High(Tokens);
  while (Last >= 0) and (Tokens[Last].Text = ';') do
    Dec(Last);
  if Last < 0 then Exit;
  First := Last;
  while (First > 0) and (Tokens[First - 1].Text <> ';') do
    Dec(First);
  Result := Copy(aScript, Tokens[First].Start, Tokens[Last].Stop - Tokens[First].Start + 1);
end;

{ Localiza o ORDER BY externo e a primeira cláusula depois dele. aOrder = -1 se
  não houver ORDER BY; aTail = quantidade de tokens se não houver cláusula. }
procedure FindOrderBy(const aTokens: TSQLTokens; out aOrder, aTail: Integer);
var
  i, SearchFrom: Integer;
begin
  aOrder := -1;
  SearchFrom := 0;
  for i := 0 to High(aTokens) do
    if aTokens[i].Depth = 0 then
    begin
      if IsWord(aTokens[i], 'FROM') then
        SearchFrom := i
      else if IsWord(aTokens[i], 'ORDER') and (i < High(aTokens)) and IsWord(aTokens[i + 1], 'BY') then
        aOrder := i;
    end;
  if aOrder >= 0 then
    SearchFrom := aOrder + 2;

  aTail := SearchFrom;
  while (aTail < Length(aTokens)) and (aTokens[aTail].Text <> ';') and
    not ((aTokens[aTail].Depth = 0) and (aTokens[aTail].Kind = tkWord) and
         AnsiMatchStr(aTokens[aTail].Text, TAIL_CLAUSES)) do
    Inc(aTail);
end;

function BuildSortedSQL(const aSQL: String; aColumn: Integer; const aDirection: String): String;
var
  Tokens: TSQLTokens;
  Order, Tail, Last: Integer;
  Head, Rest: String;
begin
  Tokens := TokenizeSQL(aSQL);
  if Length(Tokens) = 0 then Exit(aSQL);
  FindOrderBy(Tokens, Order, Tail);

  if Order >= 0 then
    Head := Copy(aSQL, 1, Tokens[Order].Start - 1)
  else
    Head := Copy(aSQL, 1, Tokens[Tail - 1].Stop);

  Rest := '';
  Last := High(Tokens);
  while (Last >= Tail) and (Tokens[Last].Text = ';') do
    Dec(Last);
  if Tail <= Last then
    Rest := LineEnding + Copy(aSQL, Tokens[Tail].Start, Tokens[Last].Stop - Tokens[Tail].Start + 1);

  Result := TrimRight(Head) + LineEnding + 'ORDER BY ' + IntToStr(aColumn) + ' ' + aDirection + Rest;
end;

function GetSortDirection(const aSQL: String; aColumn: Integer; const aFieldName: String): String;
var
  Tokens: TSQLTokens;
  Order, Tail: Integer;
begin
  Result := '';
  Tokens := TokenizeSQL(aSQL);
  FindOrderBy(Tokens, Order, Tail);
  if Order < 0 then Exit;
  if (Tail - Order < 3) or (Tail - Order > 4) then Exit;
  if (Tokens[Order + 2].Text <> IntToStr(aColumn)) and
     not SameText(Tokens[Order + 2].Text, aFieldName) then Exit;

  if Tail - Order = 3 then
    Result := 'ASC'
  else if IsWord(Tokens[Order + 3], 'ASC') or IsWord(Tokens[Order + 3], 'DESC') then
    Result := Tokens[Order + 3].Text;
end;

end.
