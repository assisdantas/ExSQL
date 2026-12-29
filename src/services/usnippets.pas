unit usnippets;

{$mode ObjFPC}{$H+}

{ Campos de um snippet: ${nome} pede um valor, ${nome:padrão} já o sugere e
  ${cursor} marca onde o cursor fica. }

interface

uses
  Classes;

{ Lista "nome=padrão", sem repetir e sem o cursor. }
procedure ListFields(const aBody: String; aFields: TStrings);
{ aIndent é acrescentado às linhas a partir da segunda. aCaret é a posição do
  cursor no resultado, a partir de 1. }
function FillSnippet(const aBody: String; aValues: TStrings; const aIndent: String; out aCaret: Integer): String;

implementation

uses
  SysUtils;

const
  CURSOR_FIELD = 'cursor';

{ Próximo campo a partir de aFrom. }
function NextField(const aBody: String; aFrom: Integer; out aStart, aStop: Integer; out aName, aDefault: String): Boolean;
var
  Content: String;
begin
  Result := False;
  aStart := Pos('${', aBody, aFrom);
  if aStart = 0 then Exit;
  aStop := Pos('}', aBody, aStart);
  if aStop = 0 then Exit;
  Content := Copy(aBody, aStart + 2, aStop - aStart - 2);
  aDefault := '';
  if Pos(':', Content) > 0 then
  begin
    aDefault := Copy(Content, Pos(':', Content) + 1, MaxInt);
    Content := Copy(Content, 1, Pos(':', Content) - 1);
  end;
  { "=" separaria o nome do valor na lista. }
  aName := StringReplace(Trim(Content), '=', ' ', [rfReplaceAll]);
  Result := True;
end;

procedure ListFields(const aBody: String; aFields: TStrings);
var
  Position, Start, Stop: Integer;
  Name, Default: String;
begin
  aFields.Clear;
  Position := 1;
  while NextField(aBody, Position, Start, Stop, Name, Default) do
  begin
    Position := Stop + 1;
    if (Name <> '') and not SameText(Name, CURSOR_FIELD) and (aFields.IndexOfName(Name) < 0) then
      aFields.Add(Name + '=' + Default);
  end;
end;

function FillSnippet(const aBody: String; aValues: TStrings; const aIndent: String; out aCaret: Integer): String;
var
  Position, Start, Stop, i: Integer;
  Name, Default: String;

  procedure Add(const aText: String);
  begin
    Result := Result + StringReplace(AdjustLineBreaks(aText, tlbsLF), #10, LineEnding + aIndent, [rfReplaceAll]);
  end;

begin
  Result := '';
  aCaret := 0;
  Position := 1;
  while NextField(aBody, Position, Start, Stop, Name, Default) do
  begin
    Add(Copy(aBody, Position, Start - Position));
    Position := Stop + 1;
    if SameText(Name, CURSOR_FIELD) then
    begin
      if aCaret = 0 then aCaret := Length(Result) + 1;
      Continue;
    end;
    i := aValues.IndexOfName(Name);
    if i >= 0 then
      Add(aValues.ValueFromIndex[i])
    else if Name = '' then
      Add(Copy(aBody, Start, Stop - Start + 1))
    else
      Add(Default);
  end;
  Add(Copy(aBody, Position, MaxInt));
  if aCaret = 0 then aCaret := Length(Result) + 1;
end;

end.
