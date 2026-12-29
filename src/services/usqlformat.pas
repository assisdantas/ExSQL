unit usqlformat;

{$mode ObjFPC}{$H+}

{ Formatação de SQL. Muda apenas espaços, quebras de linha e a caixa das
  palavras-chave; na dúvida, devolve o texto como estava. }

interface

uses
  udbtypes;

{ Formata SELECT, WITH, INSERT, UPDATE, DELETE e MERGE; o restante do script fica intacto. }
function FormatSQL(const aText: String; aType: TDBType): String;
{ Comenta as linhas com "--" ou, se todas já estiverem comentadas, descomenta. }
function ToggleLineComment(const aText: String): String;

implementation

uses
  Classes, SysUtils, StrUtils, usqltext;

const
  INDENT = '  ';

  KEYWORDS: array[0..95] of String = ('SELECT', 'DISTINCT', 'ALL', 'FROM', 'WHERE', 'GROUP', 'BY', 'HAVING', 'ORDER',
    'ASC', 'DESC', 'LIMIT', 'OFFSET', 'FETCH', 'FIRST', 'NEXT', 'ROW', 'ROWS', 'ONLY', 'UNION', 'EXCEPT', 'INTERSECT',
    'MINUS', 'JOIN', 'INNER', 'LEFT', 'RIGHT', 'FULL', 'OUTER', 'CROSS', 'NATURAL', 'ON', 'USING', 'AND', 'OR', 'NOT',
    'IN', 'EXISTS', 'BETWEEN', 'LIKE', 'ILIKE', 'IS', 'NULL', 'AS', 'CASE', 'WHEN', 'THEN', 'ELSE', 'END', 'WITH',
    'RECURSIVE', 'INSERT', 'INTO', 'VALUES', 'UPDATE', 'SET', 'DELETE', 'MERGE', 'MATCHED', 'RETURNING', 'OVER',
    'PARTITION', 'CAST', 'TRUE', 'FALSE', 'TOP', 'ANY', 'SOME', 'ESCAPE', 'NULLS', 'LAST', 'FOR', 'COUNT', 'SUM', 'MIN',
    'MAX', 'AVG', 'COALESCE', 'DEFAULT', 'CONFLICT', 'DO', 'NOTHING', 'LATERAL', 'APPLY', 'WINDOW', 'FILTER', 'WITHIN',
    'EXTRACT', 'INTERVAL', 'DATE', 'TIME', 'TIMESTAMP', 'SKIP', 'PRECEDING', 'FOLLOWING', 'UNBOUNDED');

  CLAUSES: array[0..18] of String = ('SELECT', 'FROM', 'WHERE', 'GROUP', 'HAVING', 'ORDER', 'LIMIT', 'OFFSET', 'FETCH',
    'UNION', 'EXCEPT', 'INTERSECT', 'MINUS', 'INSERT', 'VALUES', 'UPDATE', 'DELETE', 'RETURNING', 'SET');

  JOIN_WORDS: array[0..7] of String = ('JOIN', 'INNER', 'LEFT', 'RIGHT', 'FULL', 'CROSS', 'NATURAL', 'OUTER');

function SameTokens(const aOne, aTwo: String; aType: TDBType): Boolean;
var
  One, Two: TSQLTokens;
  i: Integer;
begin
  One := TokenizeSQL(aOne, aType, True);
  Two := TokenizeSQL(aTwo, aType, True);
  Result := Length(One) = Length(Two);
  if Result then
    for i := 0 to High(One) do
      if (One[i].Kind <> Two[i].Kind) or (One[i].Text <> Two[i].Text) then Exit(False);
end;

function FormatStatement(const aSQL: String; aType: TDBType): String;
type
  TLevel = record
    Broken: Boolean;    // subconsulta, com quebras de linha próprias
    Clause: String;
    Between: Boolean;
  end;
var
  Tokens: TSQLTokens;
  Levels: array of TLevel;
  Output: String;
  i, BrokenLevels: Integer;
  AtLineStart, HadSpace, HadBreak: Boolean;
  Word, Source, Previous: String;

  procedure NewLine(aExtra: Integer);
  begin
    if AtLineStart then
    begin
      { Já em linha nova: só ajusta o recuo. }
      Output := TrimRight(Output);
      if Output <> '' then Output := Output + LineEnding;
    end
    else if Output <> '' then
      Output := TrimRight(Output) + LineEnding;
    Output := Output + DupeString(INDENT, BrokenLevels + aExtra);
    AtLineStart := True;
  end;

  procedure Put(const aPart: String; aSpace: Boolean);
  begin
    if aSpace and not AtLineStart and (Output <> '') then
      Output := Output + ' ';
    Output := Output + aPart;
    AtLineStart := False;
  end;

  function StartsJoin: Boolean;
  begin
    Result := AnsiMatchStr(Word, JOIN_WORDS) and not AnsiMatchStr(Previous, JOIN_WORDS) and
      { LEFT(x, 1) e RIGHT(x, 1) são funções. }
      not ((i < High(Tokens)) and (Tokens[i + 1].Text = '('));
  end;

begin
  Result := aSQL;
  Tokens := TokenizeSQL(aSQL, aType, True);
  if Length(Tokens) = 0 then Exit;
  for i := 0 to High(Tokens) do
    if Tokens[i].Kind = tkUnterminated then Exit;

  SetLength(Levels, 1);
  Levels[0] := Default(TLevel);
  Levels[0].Broken := True;
  BrokenLevels := 0;
  Output := '';
  AtLineStart := True;
  Previous := '';

  for i := 0 to High(Tokens) do
  begin
    Source := Copy(aSQL, Tokens[i].Start, Tokens[i].Stop - Tokens[i].Start + 1);
    HadSpace := (i > 0) and (Tokens[i].Start > Tokens[i - 1].Stop + 1);
    HadBreak := HadSpace and
      (PosSet([#10, #13], Copy(aSQL, Tokens[i - 1].Stop + 1, Tokens[i].Start - Tokens[i - 1].Stop - 1)) > 0);
    Word := '';

    case Tokens[i].Kind of
      tkComment:
        begin
          if HadBreak then NewLine(0);
          Put(TrimRight(Source), True);
          { Um comentário "--" termina com a linha. }
          if Copy(Source, 1, 2) <> '/*' then NewLine(0);
          Continue;
        end;
      tkWord:
        begin
          Word := Tokens[i].Text;
          with Levels[High(Levels)] do
            if Broken then
            begin
              if StartsJoin then
              begin
                Clause := 'FROM';
                NewLine(0);
              end
              else if AnsiMatchStr(Word, CLAUSES) and not
                 (((Word = 'FROM') and AnsiMatchStr(Previous, ['DELETE', 'DISTINCT'])) or
                  ((Word = 'UPDATE') and AnsiMatchStr(Previous, ['FOR', 'THEN', 'DO', 'KEY'])) or
                  ((Word = 'INSERT') and (Previous = 'THEN')) or
                  ((Word = 'DELETE') and (Previous = 'THEN')) or
                  ((Word = 'SET') and (Previous = 'UPDATE')) or
                  ((Word = 'VALUES') and (Previous = 'DEFAULT'))) then
              begin
                Clause := Word;
                Between := False;
                NewLine(0);
              end
              else if Word = 'BETWEEN' then
                Between := True
              else if (Word = 'AND') and Between then
                Between := False
              else if ((Word = 'AND') or (Word = 'OR')) and AnsiMatchStr(Clause, ['WHERE', 'HAVING', 'FROM']) then
                NewLine(1);
            end;
          if AnsiMatchStr(Word, KEYWORDS) and (Previous <> '.') then
            Source := Word;
          Put(Source, (Previous <> '.') and (Previous <> '(') and (HadSpace or (Previous = ',')));
        end;
      else
        if Tokens[i].Text = '(' then
        begin
          Put('(', HadSpace and (Previous <> '('));
          SetLength(Levels, Length(Levels) + 1);
          Levels[High(Levels)] := Default(TLevel);
          if (i < High(Tokens)) and ((Tokens[i + 1].Text = 'SELECT') or (Tokens[i + 1].Text = 'WITH')) then
          begin
            Levels[High(Levels)].Broken := True;
            Inc(BrokenLevels);
            if Tokens[i + 1].Text = 'WITH' then NewLine(0);
          end;
        end
        else if (Tokens[i].Text = ')') and (Length(Levels) > 1) then
        begin
          if Levels[High(Levels)].Broken then
          begin
            Dec(BrokenLevels);
            NewLine(0);
          end;
          SetLength(Levels, Length(Levels) - 1);
          Put(')', False);
        end
        else if Tokens[i].Text = ',' then
        begin
          Put(',', False);
          if Levels[High(Levels)].Broken and AnsiMatchStr(Levels[High(Levels)].Clause, ['SELECT', 'SET']) then
            NewLine(1);
        end
        else
          Put(Source, (Previous <> '.') and (Previous <> '(') and (Tokens[i].Text <> '.') and
            (HadSpace or (Previous = ',')));
    end;
    Previous := Tokens[i].Text;
  end;

  Output := TrimRight(Output);
  if SameTokens(aSQL, Output, aType) then
    Result := Output;
end;

function FormatSQL(const aText: String; aType: TDBType): String;
var
  Items: TSQLStatements;
  Tokens: TSQLTokens;
  i: Integer;
begin
  Result := aText;
  Items := SplitSQL(aText, aType);
  { De trás para a frente, para não invalidar as posições. }
  for i := High(Items) downto 0 do
  begin
    Tokens := TokenizeSQL(Items[i].Text, aType);
    if (Length(Tokens) > 0) and
       AnsiMatchStr(Tokens[0].Text, ['SELECT', 'WITH', 'INSERT', 'UPDATE', 'DELETE', 'MERGE']) then
      Result := Copy(Result, 1, Items[i].Start - 1) + FormatStatement(Items[i].Text, aType) +
        Copy(Result, Items[i].Stop + 1, MaxInt);
  end;
end;

function ToggleLineComment(const aText: String): String;
var
  Lines: TStringList;
  i, First: Integer;
  AllCommented, HasText, EndsWithBreak: Boolean;
begin
  EndsWithBreak := (aText <> '') and (aText[Length(aText)] in [#10, #13]);
  Lines := TStringList.Create;
  try
    Lines.Text := aText;
    AllCommented := True;
    HasText := False;
    for i := 0 to Lines.Count - 1 do
      if Trim(Lines[i]) <> '' then
      begin
        HasText := True;
        if Copy(TrimLeft(Lines[i]), 1, 2) <> '--' then AllCommented := False;
      end;
    if not HasText then Exit(aText);

    for i := 0 to Lines.Count - 1 do
    begin
      if Trim(Lines[i]) = '' then Continue;
      if AllCommented then
      begin
        First := Pos('--', Lines[i]);
        if Copy(Lines[i], First + 2, 1) = ' ' then
          Lines[i] := Copy(Lines[i], 1, First - 1) + Copy(Lines[i], First + 3, MaxInt)
        else
          Lines[i] := Copy(Lines[i], 1, First - 1) + Copy(Lines[i], First + 2, MaxInt);
      end
      else
        Lines[i] := '-- ' + Lines[i];
    end;
    Result := Lines.Text;
    if not EndsWithBreak then
      SetLength(Result, Length(Result) - Length(LineEnding));
  finally
    Lines.Free;
  end;
end;

end.
