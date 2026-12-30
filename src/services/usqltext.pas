unit usqltext;

{$mode ObjFPC}{$H+}

{ Análise léxica mínima de SQL: ignora comentários e não confunde textos entre
  aspas com palavras-chave. }

interface

uses
  udbtypes;

type
  TSQLTokenKind = (tkWord, tkQuoted, tkSymbol, tkComment, tkUnterminated);

  TSQLToken = record
    Kind: TSQLTokenKind;
    Text: String;      // palavras em maiúsculas
    Start: Integer;    // posição do primeiro caractere
    Stop: Integer;     // posição do último caractere
    Depth: Integer;    // nível de parênteses
  end;
  TSQLTokens = array of TSQLToken;

  TSQLStatement = record
    Text: String;
    Start: Integer;    // posição do primeiro caractere no texto original
    Stop: Integer;     // posição do último caractere, sem o terminador
    Line: Integer;     // linha inicial, a partir de 1
  end;
  TSQLStatements = array of TSQLStatement;

  TSQLWarning = record
    Text: String;      // trecho do comando
    Line: Integer;     // no texto original
  end;
  TSQLWarnings = array of TSQLWarning;

{ aType ajusta aspas, escapes e comentários ao banco; dbUnknown usa as regras comuns. }
function TokenizeSQL(const aSQL: String; aType: TDBType = dbUnknown; aComments: Boolean = False): TSQLTokens;
{ Divide um script em instruções. Reconhece DELIMITER (MySQL), SET TERM
  (Firebird), "/" (Oracle), GO (SQL Server), textos com $$ (PostgreSQL) e corpos
  BEGIN..END de rotinas e gatilhos. }
function SplitSQL(const aText: String; aType: TDBType): TSQLStatements;
{ Índice da instrução na posição informada, ou -1. }
function StatementAt(const aStatements: TSQLStatements; aPosition: Integer): Integer;
function IsSelectSQL(const aSQL: String): Boolean;
{ True somente quando é seguro supor que o comando apenas lê dados. Na dúvida
  (ex.: função desconhecida, que pode gravar), devolve False. }
function IsPlainRead(const aSQL: String; aType: TDBType = dbUnknown): Boolean;
{ Consulta que pode ser repetida para ordenar ou carregar mais linhas. Aceita
  funções desconhecidas, mas não comandos que gravam. }
function IsRepeatable(const aSQL: String; aType: TDBType = dbUnknown): Boolean;
{ BEGIN ou START TRANSACTION. O ExSQL já controla a transação da aba. }
function IsBeginCommand(const aSQL: String; aType: TDBType): Boolean;
{ Comando após o qual o próprio banco confirma a transação. }
function CommitsImplicitly(const aSQL: String; aType: TDBType): Boolean;
{ Comando que o banco recusa dentro de uma transação. }
function ForbidsTransaction(const aSQL: String; aType: TDBType): Boolean;
{ INSERT, UPDATE, DELETE e MERGE que devolvem linhas (RETURNING ou OUTPUT). }
function ReturnsRows(const aSQL: String; aType: TDBType): Boolean;
function IsCommitCommand(const aSQL: String): Boolean;
function IsRollbackCommand(const aSQL: String): Boolean;
{ Comandos que excluem objetos ou atingem todas as linhas de uma tabela: DROP,
  TRUNCATE, e DELETE e UPDATE sem WHERE. Não olha dentro de rotinas, nem de textos
  executados por elas. }
function FindDestructive(const aStatements: TSQLStatements; aType: TDBType): TSQLWarnings;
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

{ Lê o próximo elemento a partir de aPos, inclusive comentários. aDelimiter é o
  terminador em uso, que nunca é incorporado a uma palavra. Depth não é preenchido. }
function ReadToken(const aSQL: String; aType: TDBType; const aDelimiter: String;
  var aPos: Integer; out aToken: TSQLToken): Boolean;
var
  Len, i: Integer;

  procedure Finish(aKind: TSQLTokenKind; aStop: Integer);
  begin
    aToken.Kind := aKind;
    aToken.Stop := aStop;
    aToken.Text := Copy(aSQL, aToken.Start, aStop - aToken.Start + 1);
    if aKind = tkWord then
      aToken.Text := UpperCase(aToken.Text);
    aPos := aStop + 1;
  end;

  procedure ReadQuoted(aOpen: Integer; aClose: Char; aEscapes: Boolean);
  begin
    i := aOpen + 1;
    while i <= Len do
    begin
      if aEscapes and (aSQL[i] = '\') then
        Inc(i)
      else if aSQL[i] = aClose then
      begin
        if (i < Len) and (aSQL[i + 1] = aClose) then
          Inc(i)
        else
        begin
          Finish(tkQuoted, i);
          Exit;
        end;
      end;
      Inc(i);
    end;
    Finish(tkUnterminated, Len);
  end;

  { Texto terminado por uma sequência fixa, sem escapes. }
  procedure ReadUntil(const aEnd: String; aFrom: Integer; aKind: TSQLTokenKind);
  begin
    i := PosEx(aEnd, aSQL, aFrom);
    if i = 0 then
      Finish(tkUnterminated, Len)
    else
      Finish(aKind, i + Length(aEnd) - 1);
  end;

  procedure ReadBlockComment;
  var
    Level: Integer;
  begin
    if not (aType in [dbPostgres, dbMSSQL]) then
    begin
      ReadUntil('*/', aPos + 2, tkComment);
      Exit;
    end;
    { Estes bancos aceitam comentários aninhados. }
    Level := 1;
    i := aPos + 2;
    while (i < Len) and (Level > 0) do
      if (aSQL[i] = '*') and (aSQL[i + 1] = '/') then
      begin
        Dec(Level);
        Inc(i, 2);
      end
      else if (aSQL[i] = '/') and (aSQL[i + 1] = '*') then
      begin
        Inc(Level);
        Inc(i, 2);
      end
      else
        Inc(i);
    if Level > 0 then
      Finish(tkUnterminated, Len)
    else
      Finish(tkComment, i - 1);
  end;

  function LineCommentHere: Boolean;
  begin
    if aSQL[aPos] = '#' then
      Exit(aType in [dbMySQL, dbMariaDB]);
    Result := Copy(aSQL, aPos, 2) = '--';
    { No MySQL, "--" só inicia comentário quando seguido de espaço. }
    if Result and (aType in [dbMySQL, dbMariaDB]) and (aPos + 2 <= Len) then
      Result := aSQL[aPos + 2] <= ' ';
  end;

  { $$ ou $marca$; devolve '' se não for o início de um texto. }
  function DollarTag: String;
  begin
    Result := '';
    if (aType <> dbPostgres) or (aSQL[aPos] <> '$') then Exit;
    i := aPos + 1;
    if (i <= Len) and (aSQL[i] in ['0'..'9']) then Exit;
    while (i <= Len) and (aSQL[i] in ['A'..'Z', 'a'..'z', '0'..'9', '_', #128..#255]) do
      Inc(i);
    if (i <= Len) and (aSQL[i] = '$') then
      Result := Copy(aSQL, aPos, i - aPos + 1);
  end;

  function DelimiterAt(aIndex: Integer): Boolean;
  begin
    Result := (aDelimiter <> '') and (Copy(aSQL, aIndex, Length(aDelimiter)) = aDelimiter);
  end;

var
  Tag: String;
  Close: Char;
begin
  Len := Length(aSQL);
  while (aPos <= Len) and (aSQL[aPos] <= ' ') do
    Inc(aPos);
  Result := aPos <= Len;
  aToken := Default(TSQLToken);
  if not Result then Exit;
  aToken.Start := aPos;

  if LineCommentHere then
  begin
    i := aPos;
    while (i <= Len) and not (aSQL[i] in [#10, #13]) do
      Inc(i);
    Finish(tkComment, i - 1);
    Exit;
  end;
  if Copy(aSQL, aPos, 2) = '/*' then
  begin
    ReadBlockComment;
    Exit;
  end;
  if DelimiterAt(aPos) then
  begin
    Finish(tkSymbol, aPos + Length(aDelimiter) - 1);
    Exit;
  end;
  Tag := DollarTag;
  if Tag <> '' then
  begin
    ReadUntil(Tag, aPos + Length(Tag), tkQuoted);
    Exit;
  end;

  case aSQL[aPos] of
    '''', '"':
      ReadQuoted(aPos, aSQL[aPos], aType in [dbMySQL, dbMariaDB]);
    '`':
      ReadQuoted(aPos, '`', False);
    '[':
      if aType in [dbUnknown, dbMSSQL, dbSQLite3, dbODBC] then
        ReadQuoted(aPos, ']', False)
      else
        Finish(tkSymbol, aPos);
    'A'..'Z', 'a'..'z', '_', #128..#255:
      begin
        { E'...' (PostgreSQL) e q'[...]' (Oracle) }
        if (aType = dbPostgres) and (aSQL[aPos] in ['E', 'e']) and (Copy(aSQL, aPos + 1, 1) = '''') then
        begin
          ReadQuoted(aPos + 1, '''', True);
          Exit;
        end;
        if (aType = dbOracle) and (aSQL[aPos] in ['Q', 'q']) and (Copy(aSQL, aPos + 1, 1) = '''') and
           (aPos + 2 <= Len) then
        begin
          Close := aSQL[aPos + 2];
          case Close of
            '[': Close := ']';
            '(': Close := ')';
            '{': Close := '}';
            '<': Close := '>';
          end;
          ReadUntil(Close + '''', aPos + 3, tkQuoted);
          Exit;
        end;
        i := aPos;
        while (i <= Len) and (aSQL[i] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '$', '#', #128..#255]) and
              not DelimiterAt(i) do
          Inc(i);
        Finish(tkWord, i - 1);
      end;
    '0'..'9':
      begin
        i := aPos;
        while (i <= Len) and (aSQL[i] in ['0'..'9', '.']) do
          Inc(i);
        Finish(tkSymbol, i - 1);
      end;
    else
      Finish(tkSymbol, aPos);
  end;
end;

function TokenizeSQL(const aSQL: String; aType: TDBType; aComments: Boolean): TSQLTokens;
var
  Token: TSQLToken;
  Position, Depth, Count: Integer;
begin
  Result := nil;
  Count := 0;
  Depth := 0;
  Position := 1;
  while ReadToken(aSQL, aType, '', Position, Token) do
  begin
    if (Token.Kind = tkComment) and not aComments then Continue;
    if Token.Text = ')' then Dec(Depth);
    Token.Depth := Depth;
    if Token.Text = '(' then Inc(Depth);
    if Count = Length(Result) then
      SetLength(Result, Count * 2 + 16);
    Result[Count] := Token;
    Inc(Count);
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

function IsPlainRead(const aSQL: String; aType: TDBType): Boolean;
var
  Tokens: TSQLTokens;
  i: Integer;
begin
  Result := False;
  Tokens := TokenizeSQL(aSQL, aType);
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

function IsRepeatable(const aSQL: String; aType: TDBType): Boolean;
var
  Tokens: TSQLTokens;
  i: Integer;
begin
  Result := False;
  Tokens := TokenizeSQL(aSQL, aType);
  if (Length(Tokens) = 0) or not (IsWord(Tokens[0], 'SELECT') or IsWord(Tokens[0], 'WITH')) then Exit;
  for i := 0 to High(Tokens) do
    if (Tokens[i].Kind = tkUnterminated) or
       ((Tokens[i].Kind = tkWord) and AnsiMatchStr(Tokens[i].Text, WRITE_WORDS)) or
       ((Tokens[i].Text = ';') and (i < High(Tokens))) then Exit;
  Result := True;
end;

function WordAt(const aTokens: TSQLTokens; aIndex: Integer): String;
begin
  Result := '';
  if (aIndex < Length(aTokens)) and (aTokens[aIndex].Kind = tkWord) then
    Result := aTokens[aIndex].Text;
end;

function IsBeginCommand(const aSQL: String; aType: TDBType): Boolean;
var
  Tokens: TSQLTokens;
begin
  Result := False;
  if not (aType in [dbPostgres, dbMySQL, dbMariaDB, dbSQLite3, dbMSSQL]) then Exit;
  Tokens := TokenizeSQL(aSQL, aType);
  if WordAt(Tokens, 0) = 'START' then
    Exit(WordAt(Tokens, 1) = 'TRANSACTION');
  if WordAt(Tokens, 0) <> 'BEGIN' then Exit;
  Result := ((Length(Tokens) = 1) and (aType <> dbMSSQL)) or
    ((Length(Tokens) = 2) and (Tokens[1].Text = ';')) or
    AnsiMatchStr(WordAt(Tokens, 1), ['TRANSACTION', 'TRAN', 'WORK', 'DEFERRED', 'IMMEDIATE', 'EXCLUSIVE']);
end;

function CommitsImplicitly(const aSQL: String; aType: TDBType): Boolean;
var
  Tokens: TSQLTokens;
begin
  Result := False;
  if not (aType in [dbMySQL, dbMariaDB, dbOracle]) then Exit;
  Tokens := TokenizeSQL(aSQL, aType);
  Result := AnsiMatchStr(WordAt(Tokens, 0), ['CREATE', 'ALTER', 'DROP', 'TRUNCATE', 'RENAME', 'GRANT', 'REVOKE']) and
    not ((aType <> dbOracle) and (WordAt(Tokens, 1) = 'TEMPORARY'));
end;

function ForbidsTransaction(const aSQL: String; aType: TDBType): Boolean;
var
  Tokens: TSQLTokens;
  i: Integer;
begin
  Result := False;
  Tokens := TokenizeSQL(aSQL, aType);
  case aType of
    dbSQLite3:
      Result := (WordAt(Tokens, 0) = 'VACUUM') or
        { Sem "=", PRAGMA apenas consulta o valor. }
        ((WordAt(Tokens, 0) = 'PRAGMA') and (Length(Tokens) > 3) and (Tokens[2].Text = '=') and
         AnsiMatchStr(WordAt(Tokens, 1), ['JOURNAL_MODE', 'FOREIGN_KEYS', 'SYNCHRONOUS']));
    dbPostgres:
      begin
        Result := (WordAt(Tokens, 0) = 'VACUUM') or
          (AnsiMatchStr(WordAt(Tokens, 0), ['CREATE', 'DROP']) and
           AnsiMatchStr(WordAt(Tokens, 1), ['DATABASE', 'TABLESPACE'])) or
          ((WordAt(Tokens, 0) = 'ALTER') and (WordAt(Tokens, 1) = 'SYSTEM'));
        if not Result and AnsiMatchStr(WordAt(Tokens, 0), ['CREATE', 'DROP', 'REINDEX']) then
          for i := 1 to 4 do
            if WordAt(Tokens, i) = 'CONCURRENTLY' then Result := True;
      end;
  end;
end;

function ReturnsRows(const aSQL: String; aType: TDBType): Boolean;
var
  Tokens: TSQLTokens;
  Wanted: String;
  i: Integer;
begin
  Result := False;
  Wanted := 'RETURNING';
  if aType in [dbMSSQL, dbODBC] then Wanted := 'OUTPUT';
  Tokens := TokenizeSQL(aSQL, aType);
  for i := 0 to High(Tokens) do
    if (Tokens[i].Depth = 0) and IsWord(Tokens[i], Wanted) then Exit(True);
end;

{ Um comando pode começar em aIndex? Separa DELETE de ON DELETE CASCADE, UPDATE de
  FOR UPDATE, e assim por diante. }
function StartsCommand(const aTokens: TSQLTokens; aIndex: Integer; aType: TDBType): Boolean;
var
  Previous: String;
begin
  { TRUNCATE(x, 1) e UPDATE(coluna) são funções; DO UPDATE SET é parte de INSERT. }
  if (aIndex < High(aTokens)) and ((aTokens[aIndex + 1].Text = '(') or IsWord(aTokens[aIndex + 1], 'SET') or
     IsWord(aTokens[aIndex + 1], 'STATISTICS')) then Exit(False);
  if aIndex = 0 then Exit(True);
  Previous := aTokens[aIndex - 1].Text;
  if (Previous = 'THEN') and IsWord(aTokens[0], 'MERGE') then Exit(False);
  { No SQL Server, os comandos de um lote dispensam separador. }
  if aType = dbMSSQL then
    Exit(not AnsiMatchStr(Previous, ['ON', 'FOR', 'AFTER', 'OF', 'INSTEAD', ',', '.', '@']));
  Result := AnsiMatchStr(Previous, ['(', ')', ';', 'BEGIN', 'THEN', 'ELSE', 'LOOP', 'DO', 'ANALYZE', 'VERBOSE']);
end;

{ Último token do comando que começa em aIndex. aFiltered: há WHERE nele, sem
  contar os de subconsultas. }
function CommandEnd(const aTokens: TSQLTokens; aIndex: Integer; aType: TDBType; out aFiltered: Boolean): Integer;
var
  Cases, Level: Integer;
  Word: String;
begin
  aFiltered := False;
  Cases := 0;
  Level := aTokens[aIndex].Depth;
  Result := aIndex;
  while Result < High(aTokens) do
  begin
    if aTokens[Result + 1].Depth < Level then Exit;
    if aTokens[Result + 1].Depth = Level then
    begin
      if aTokens[Result + 1].Text = ';' then Exit;
      Word := WordAt(aTokens, Result + 1);
      if Word = 'CASE' then
        Inc(Cases)
      else if (Word = 'END') and (Cases > 0) then
        Dec(Cases)
      else if (Cases = 0) and (Word <> '') then
      begin
        if Word = 'WHERE' then
          aFiltered := True
        else if AnsiMatchStr(Word, ['END', 'ELSE', 'SELECT']) or
           (AnsiMatchStr(Word, ['DELETE', 'UPDATE', 'DROP', 'TRUNCATE', 'INSERT', 'MERGE', 'EXEC', 'EXECUTE', 'IF', 'WHILE',
             'DECLARE', 'ALTER', 'CREATE']) and StartsCommand(aTokens, Result + 1, aType)) then
          Exit;
      end;
    end;
    Inc(Result);
  end;
end;

function DestroysData(const aTokens: TSQLTokens; aIndex: Integer; aType: TDBType; out aLast: Integer): Boolean;
var
  Word: String;
  Filtered: Boolean;
  i: Integer;
begin
  Result := False;
  Word := WordAt(aTokens, aIndex);
  if not AnsiMatchStr(Word, ['DROP', 'TRUNCATE', 'DELETE', 'UPDATE']) then Exit;
  if IsWord(aTokens[0], 'ALTER') and (aIndex > 0) and AnsiMatchStr(Word, ['DROP', 'TRUNCATE']) then
  begin
    { Retirar uma regra ou um valor padrão não apaga dados. }
    if AnsiMatchStr(WordAt(aTokens, aIndex + 1), ['CONSTRAINT', 'DEFAULT', 'NOT', 'INDEX', 'KEY', 'PRIMARY', 'FOREIGN',
       'CHECK', 'UNIQUE', 'IDENTITY', 'EXPRESSION', 'STATISTICS']) then Exit;
  end
  else if not StartsCommand(aTokens, aIndex, aType) then
    Exit;

  aLast := CommandEnd(aTokens, aIndex, aType, Filtered);
  if (Word = 'DELETE') or (Word = 'UPDATE') then Exit(not Filtered);
  { Tabelas temporárias. }
  if WordAt(aTokens, aIndex + 1) = 'TEMPORARY' then Exit;
  if aType = dbMSSQL then
    for i := aIndex + 1 to aLast do
      if aTokens[i].Text = '#' then Exit;
  Result := True;
end;

{ Rotinas só são gravadas, permissões não executam nada, e EXPLAIN só executa com
  ANALYZE. }
function OnlyDefines(const aTokens: TSQLTokens): Boolean;
var
  i: Integer;
begin
  Result := AnsiMatchStr(WordAt(aTokens, 0), ['GRANT', 'REVOKE', 'DENY', 'COMMENT']);
  if AnsiMatchStr(WordAt(aTokens, 0), ['CREATE', 'ALTER', 'RECREATE']) then
  begin
    for i := 1 to 7 do
      if AnsiMatchStr(WordAt(aTokens, i), ['PROCEDURE', 'PROC', 'FUNCTION', 'TRIGGER', 'PACKAGE', 'EVENT', 'RULE']) then
        Exit(True)
      else if AnsiMatchStr(WordAt(aTokens, i), ['TABLE', 'VIEW', 'INDEX']) then
        Break;
  end
  else if AnsiMatchStr(WordAt(aTokens, 0), ['EXPLAIN', 'DESCRIBE', 'DESC']) then
  begin
    for i := 1 to 4 do
      if WordAt(aTokens, i) = 'ANALYZE' then Exit(False);
    Result := True;
  end;
end;

{ Trecho em uma linha só, encurtado. }
function Excerpt(const aText: String): String;
const
  MAX_LENGTH = 70;
var
  i, Count: Integer;
begin
  Result := '';
  Count := 0;
  for i := 1 to Length(aText) do
  begin
    if (aText[i] <= ' ') and ((Result = '') or (Result[Length(Result)] = ' ')) then Continue;
    { Não divide uma letra acentuada. }
    if (Ord(aText[i]) and $C0) <> $80 then Inc(Count);
    if Count > MAX_LENGTH then Exit(TrimRight(Result) + '...');
    if aText[i] <= ' ' then
      Result := Result + ' '
    else
      Result := Result + aText[i];
  end;
end;

function FindDestructive(const aStatements: TSQLStatements; aType: TDBType): TSQLWarnings;
var
  Tokens: TSQLTokens;
  i, j, k, Last, Count: Integer;
begin
  Result := nil;
  Count := 0;
  for i := 0 to High(aStatements) do
  begin
    Tokens := TokenizeSQL(aStatements[i].Text, aType);
    if (Length(Tokens) = 0) or OnlyDefines(Tokens) then Continue;
    for j := 0 to High(Tokens) do
      if (Tokens[j].Kind = tkWord) and DestroysData(Tokens, j, aType, Last) then
      begin
        if Count = Length(Result) then SetLength(Result, Count * 2 + 8);
        Result[Count].Text := Excerpt(Copy(aStatements[i].Text, Tokens[j].Start, Tokens[Last].Stop - Tokens[j].Start + 1));
        if (Tokens[j].Text = 'DELETE') or (Tokens[j].Text = 'UPDATE') then
          Result[Count].Text := Result[Count].Text + ' (sem WHERE)';
        Result[Count].Line := aStatements[i].Line;
        for k := 1 to Tokens[j].Start - 1 do
          if aStatements[i].Text[k] = #10 then Inc(Result[Count].Line);
        Inc(Count);
      end;
  end;
  SetLength(Result, Count);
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

{ Texto sem espaços da linha que começa em aPos, se nada houver antes nela. }
function WholeLineAt(const aText: String; aPos: Integer; out aNext: Integer): String;
var
  First, Last: Integer;
begin
  Result := '';
  First := aPos;
  while (First > 1) and not (aText[First - 1] in [#10, #13]) do
  begin
    Dec(First);
    if aText[First] > ' ' then Exit;
  end;
  Last := aPos;
  while (Last <= Length(aText)) and not (aText[Last] in [#10, #13]) do
    Inc(Last);
  aNext := Last;
  Result := Trim(Copy(aText, aPos, Last - aPos));
end;

function IsBatchSeparator(const aLine: String; aType: TDBType): Boolean;
begin
  case aType of
    dbMSSQL: Result := SameText(aLine, 'GO') or SameText(aLine, 'GO;');
    dbOracle: Result := aLine = '/';
    else Result := False;
  end;
end;

{ Lotes do SQL Server com variáveis ou blocos precisam ser enviados inteiros. }
function NeedsWholeBatch(const aText: String): Boolean;
var
  Tokens: TSQLTokens;
  i: Integer;
begin
  Tokens := TokenizeSQL(aText, dbMSSQL);
  Result := True;
  for i := 0 to High(Tokens) do
    if (Tokens[i].Text = '@') or ((Tokens[i].Kind = tkWord) and
       AnsiMatchStr(Tokens[i].Text, ['DECLARE', 'BEGIN', 'IF', 'WHILE', 'PROCEDURE', 'PROC', 'FUNCTION', 'TRIGGER'])) then
      Exit;
  Result := False;
end;

function SplitSQL(const aText: String; aType: TDBType): TSQLStatements;
var
  Position, Next, First, Last, Count, Words, Depth, Line, LinePos: Integer;
  Delimiter, FirstWord, LastWord, WholeLine: String;
  IsBlock, SeenBegin, SeenAs, SeenParen: Boolean;
  Token: TSQLToken;

  procedure Reset;
  begin
    First := 0;
    Last := 0;
    Words := 0;
    Depth := 0;
    FirstWord := '';
    LastWord := '';
    IsBlock := False;
    SeenBegin := False;
    SeenAs := False;
    SeenParen := False;
  end;

  procedure AddRange(aFirst, aLast: Integer);
  begin
    while LinePos < aFirst do
    begin
      if aText[LinePos] = #10 then Inc(Line);
      Inc(LinePos);
    end;
    if Count = Length(Result) then
      SetLength(Result, Count * 2 + 8);
    Result[Count].Start := aFirst;
    Result[Count].Stop := aLast;
    Result[Count].Line := Line;
    Result[Count].Text := Copy(aText, aFirst, aLast - aFirst + 1);
    Inc(Count);
  end;

  procedure Finish;
  var
    Inner: TSQLStatements;
    Base, i: Integer;
  begin
    if First > 0 then
    begin
      if (aType = dbMSSQL) and not NeedsWholeBatch(Copy(aText, First, Last - First + 1)) then
      begin
        Base := First;
        Inner := SplitSQL(Copy(aText, First, Last - First + 1), dbUnknown);
        for i := 0 to High(Inner) do
          AddRange(Base + Inner[i].Start - 1, Base + Inner[i].Stop - 1);
      end
      else
        AddRange(First, Last);
    end;
    Reset;
  end;

  { DELIMITER e SET TERM; aqui aPos está no início de uma instrução. }
  function ReadDirective: Boolean;
  var
    Parts: array of String;
  begin
    Result := False;
    if not (aType in [dbMySQL, dbMariaDB, dbFirebird]) then Exit;
    if not AnsiMatchText(Token.Text, ['DELIMITER', 'SET']) then Exit;
    WholeLine := WholeLineAt(aText, Token.Start, Next);
    Parts := WholeLine.Split([' ', #9], TStringSplitOptions.ExcludeEmpty);
    if (aType <> dbFirebird) and (Length(Parts) >= 2) and SameText(Parts[0], 'DELIMITER') then
      Delimiter := Parts[1]
    else if (aType = dbFirebird) and (Length(Parts) >= 3) and SameText(Parts[0], 'SET') and SameText(Parts[1], 'TERM') then
    begin
      Delimiter := Parts[2];
      { "SET TERM ^;" sem espaço antes do terminador atual }
      if (Length(Parts) = 3) and (Length(Delimiter) > 1) then
        SetLength(Delimiter, Length(Delimiter) - 1);
    end
    else
      Exit;
    Position := Next;
    Result := True;
  end;

  procedure CheckWord;
  begin
    Inc(Words);
    if Words = 1 then FirstWord := Token.Text;

    if not IsBlock then
    begin
      case aType of
        dbMSSQL: ;
        dbPostgres:
          { As demais rotinas usam texto com $$. }
          if (Token.Text = 'ATOMIC') and (LastWord = 'BEGIN') then
          begin
            IsBlock := True;
            SeenBegin := True;
            Depth := 1;
          end;
        else
          IsBlock := (not SeenParen and (Words <= 8) and AnsiMatchStr(FirstWord, ['CREATE', 'ALTER', 'RECREATE']) and
              (AnsiMatchStr(Token.Text, ['PROCEDURE', 'FUNCTION', 'TRIGGER', 'PACKAGE', 'EVENT']) or
               ((aType = dbOracle) and (Token.Text = 'TYPE')))) or
            ((aType = dbOracle) and (Words = 1) and AnsiMatchStr(FirstWord, ['BEGIN', 'DECLARE'])) or
            ((aType = dbFirebird) and (Words = 2) and (FirstWord = 'EXECUTE') and (Token.Text = 'BLOCK'));
      end;
    end
    else if Token.Text = 'AS' then
      SeenAs := True
    else if Token.Text = 'BEGIN' then
    begin
      SeenBegin := True;
      Inc(Depth);
    end
    else if Token.Text = 'CASE' then
    begin
      if LastWord <> 'END' then Inc(Depth);
    end
    else if Token.Text = 'END' then
      Dec(Depth)
    else if (LastWord = 'END') and AnsiMatchStr(Token.Text, ['IF', 'LOOP', 'WHILE', 'REPEAT']) then
      { END IF e semelhantes não fecham um BEGIN. }
      Inc(Depth);
    LastWord := Token.Text;
  end;

begin
  Result := nil;
  Count := 0;
  Line := 1;
  LinePos := 1;
  Position := 1;
  Delimiter := ';';
  Reset;

  while ReadToken(aText, aType, Delimiter, Position, Token) do
  begin
    if Token.Kind = tkComment then Continue;

    if aType in [dbMSSQL, dbOracle] then
      if IsBatchSeparator(WholeLineAt(aText, Token.Start, Next), aType) then
      begin
        Finish;
        Position := Next;
        Continue;
      end;

    if (Token.Text = Delimiter) and (Token.Kind = tkSymbol) and (aType <> dbMSSQL) and
       ((Delimiter <> ';') or not IsBlock or
        ((aType <> dbOracle) and (Depth <= 0) and (SeenBegin or not SeenAs))) then
    begin
      Finish;
      Continue;
    end;

    if First = 0 then
    begin
      if ReadDirective then Continue;
      First := Token.Start;
    end;
    Last := Token.Stop;
    if Token.Kind = tkWord then
      CheckWord
    else
    begin
      if Token.Text = '(' then SeenParen := True;
      LastWord := '';
    end;
  end;
  Finish;
  SetLength(Result, Count);
end;

function StatementAt(const aStatements: TSQLStatements; aPosition: Integer): Integer;
var
  i: Integer;
begin
  Result := -1;
  for i := 0 to High(aStatements) do
    { Logo depois do terminador ainda pertence à instrução. }
    if aPosition <= aStatements[i].Stop + 2 then
      Exit(i);
  Result := High(aStatements);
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
