unit usqlsecrets;

{$mode ObjFPC}{$H+}

{ Retira senhas de comandos antes de gravá-los no histórico. Na dúvida, esconde:
  perder um texto que não era senha é menos grave que guardar uma. }

interface

uses
  udbtypes;

const
  SECRET_MASK = '***';

{ aFound informa se algo foi substituído. }
function MaskSecrets(const aSQL: String; aType: TDBType; out aFound: Boolean): String;

implementation

uses
  SysUtils, StrUtils, RegExpr, usqltext;

function IsLiteral(const aToken: TSQLToken): Boolean;
begin
  Result := (aToken.Kind in [tkQuoted, tkUnterminated]) and (aToken.Text <> '');
end;

{ Ex.: PASSWORD, OLD_PASSWORD, "senha", user_pwd. }
function NamesSecret(const aToken: TSQLToken): Boolean;
const
  NAMES: array[0..6] of String = ('PASSWORD', 'PASSWD', 'PASSPHRASE', 'PWD', 'SENHA', 'SECRET', 'APIKEY');
var
  Name: String;
  i: Integer;
begin
  Result := False;
  { Um texto entre aspas simples é valor, e não nome. }
  if (aToken.Kind = tkQuoted) and (aToken.Text[1] = '''') then Exit;
  if not (aToken.Kind in [tkWord, tkQuoted]) then Exit;
  Name := UpperCase(aToken.Text);
  for i := Low(NAMES) to High(NAMES) do
    if Pos(NAMES[i], Name) > 0 then Exit(True);
end;

{ Senhas dentro de textos, como em uma string de conexão ou endereço. }
function MaskInside(const aText: String): String;
var
  Reg: TRegExpr;
begin
  Result := aText;
  Reg := TRegExpr.Create;
  try
    Reg.ModifierI := True;
    Reg.Expression := '((?:password|passwd|pwd|senha|secret)\s*=\s*)[^\s;''"&]+';
    if Reg.Exec(Result) then
      Result := Reg.Replace(Result, '$1' + SECRET_MASK, True);
    Reg.Expression := '(://[^\s:/@'']+:)[^\s@'']+@';
    if Reg.Exec(Result) then
      Result := Reg.Replace(Result, '$1' + SECRET_MASK + '@', True);
  finally
    Reg.Free;
  end;
end;

function MaskSecrets(const aSQL: String; aType: TDBType; out aFound: Boolean): String;
var
  Tokens: TSQLTokens;
  Hidden: array of Boolean;
  i, j, Last: Integer;
  Piece, NewPiece: String;
begin
  aFound := False;
  Result := '';
  Tokens := TokenizeSQL(aSQL, aType, True);
  SetLength(Hidden, Length(Tokens));
  for i := 0 to High(Tokens) do Hidden[i] := False;

  for i := 0 to High(Tokens) do
  begin
    if Tokens[i].Kind = tkComment then Continue;
    if (Tokens[i].Kind = tkWord) and (Tokens[i].Text = 'IDENTIFIED') then
    begin
      { IDENTIFIED BY senha [REPLACE antiga], IDENTIFIED WITH plugin AS 'hash'.
        No Oracle a senha pode vir sem aspas. }
      j := i + 1;
      while (j <= High(Tokens)) and (Tokens[j].Text <> ';') do
      begin
        if (Tokens[j].Kind = tkWord) and AnsiMatchStr(Tokens[j].Text, ['BY', 'REPLACE', 'AS', 'USING', 'VALUES', 'PASSWORD']) and
           (j < High(Tokens)) and (Tokens[j + 1].Kind in [tkWord, tkQuoted, tkUnterminated]) and
           not AnsiMatchStr(Tokens[j + 1].Text, ['VALUES', 'PASSWORD', 'RANDOM']) then
          Hidden[j + 1] := True
        else if IsLiteral(Tokens[j]) and (Tokens[j].Text[1] = '''') and (Tokens[j - 1].Text <> 'WITH') then
          Hidden[j] := True;
        Inc(j);
      end;
    end
    else if (Tokens[i].Kind = tkWord) and AnsiMatchStr(Tokens[i].Text, ['SP_ADDLOGIN', 'SP_PASSWORD', 'SP_SETAPPROLE', 'SP_ADDLINKEDSRVLOGIN']) then
    begin
      j := i + 1;
      while (j <= High(Tokens)) and (Tokens[j].Text <> ';') do
      begin
        if IsLiteral(Tokens[j]) then Hidden[j] := True;
        Inc(j);
      end;
    end
    else if NamesSecret(Tokens[i]) then
    begin
      { PASSWORD 'x', PASSWORD = N'x', PASSWORD FOR usuario = PASSWORD('x'). }
      j := i + 1;
      Last := i + 12;
      while (j <= High(Tokens)) and (j <= Last) and not IsLiteral(Tokens[j]) and
        ((Tokens[j].Kind = tkComment) or
         AnsiMatchStr(Tokens[j].Text, ['=', '(', ':', '>', 'N', 'E', 'TO', 'AS', 'IN', 'LIKE', 'ENCRYPTED', 'HASHED'])) do
        Inc(j);
      if (Tokens[i].Text = 'PASSWORD') and (j <= High(Tokens)) and (Tokens[j].Text = 'FOR') then
        while (j <= High(Tokens)) and (Tokens[j].Text <> ';') and (Tokens[j].Text <> '=') do Inc(j);
      while (j <= High(Tokens)) and AnsiMatchStr(Tokens[j].Text, ['=', '(', 'PASSWORD']) do Inc(j);
      if (j <= High(Tokens)) and IsLiteral(Tokens[j]) then
      begin
        Hidden[j] := True;
        { Listas: senha in ('a', 'b'). }
        while (j + 2 <= High(Tokens)) and (Tokens[j + 1].Text = ',') and IsLiteral(Tokens[j + 2]) and
          (Tokens[j].Depth > Tokens[i].Depth) do
        begin
          Inc(j, 2);
          Hidden[j] := True;
        end;
      end;
    end;
  end;

  Last := 1;
  for i := 0 to High(Tokens) do
  begin
    Piece := Copy(aSQL, Tokens[i].Start, Tokens[i].Stop - Tokens[i].Start + 1);
    if Hidden[i] then
    begin
      { Texto sem fechamento: não se sabe onde a senha termina. }
      NewPiece := '''' + SECRET_MASK + '''';
      if Tokens[i].Kind = tkWord then NewPiece := SECRET_MASK;
    end
    else if Tokens[i].Kind in [tkQuoted, tkUnterminated, tkComment] then
      NewPiece := MaskInside(Piece)
    else
      Continue;
    if NewPiece = Piece then Continue;
    aFound := True;
    Result := Result + Copy(aSQL, Last, Tokens[i].Start - Last) + NewPiece;
    Last := Tokens[i].Stop + 1;
  end;
  Result := Result + Copy(aSQL, Last, MaxInt);
end;

end.
