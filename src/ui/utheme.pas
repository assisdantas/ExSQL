unit utheme;

{$mode ObjFPC}{$H+}

{ Tema claro ou escuro. O escuro é escolhido uma vez, antes de criar qualquer
  janela, e vale até o ExSQL ser fechado. Fora do Windows, segue o do sistema. }

interface

uses
  Graphics, usettings;

type
  TThemeColors = record
    Keyword, Comment, Text, Number, Symbol: TColor;   // editor
    CurrentLine, ErrorLine, ErrorText: TColor;
    GridLine: TColor;
  end;

procedure InitTheme(aMode: TThemeMode);
function DarkTheme: Boolean;
function ThemeColors: TThemeColors;
{ Chamar depois de criar a janela de um formulário com menu. }
procedure ApplyThemeToMenuBar(aWnd: PtrUInt);

implementation

{$IFDEF WINDOWS}
uses
  Windows, Registry, udarkmode;
{$ENDIF}

const
  LIGHT: TThemeColors = (Keyword: $00A8431F; Comment: $004B7F2A; Text: $001F3FB0; Number: $00A03A7A; Symbol: clWindowText;
    CurrentLine: $00FBF3EA; ErrorLine: $00C8C8FF; ErrorText: clBlack; GridLine: $00DDD9D5);
  DARK: TThemeColors = (Keyword: $00F7A86C; Comment: $0079A86A; Text: $0084B0E8; Number: $00F597B6; Symbol: clWindowText;
    CurrentLine: $00302C29; ErrorLine: $003A2F6E; ErrorText: clWhite; GridLine: $00453F3C);

var
  FDark: Boolean = False;

{$IFNDEF WINDOWS}
var
  FChecked: Boolean = False;

{ Só dá para saber pelas cores, depois de iniciada a interface. }
procedure CheckSystemColors;
var
  Color: TColor;
begin
  if FChecked then Exit;
  FChecked := True;
  Color := ColorToRGB(clWindow);
  FDark := Red(Color) + Green(Color) + Blue(Color) < 384;
end;
{$ENDIF}

function DarkTheme: Boolean;
begin
  {$IFNDEF WINDOWS}CheckSystemColors;{$ENDIF}
  Result := FDark;
end;

function ThemeColors: TThemeColors;
begin
  if DarkTheme then
    Result := DARK
  else
    Result := LIGHT;
end;

{$IFDEF WINDOWS}
function SystemIsDark: Boolean;
begin
  Result := False;
  with TRegistry.Create(KEY_READ) do
  try
    RootKey := HKEY_CURRENT_USER;
    if OpenKeyReadOnly('Software\Microsoft\Windows\CurrentVersion\Themes\Personalize') and ValueExists('AppsUseLightTheme') then
      Result := ReadInteger('AppsUseLightTheme') = 0;
  finally
    Free;
  end;
end;
{$ENDIF}

procedure InitTheme(aMode: TThemeMode);
begin
  {$IFDEF WINDOWS}
  if FDark then Exit;
  if (aMode = tmDark) or ((aMode = tmSystem) and SystemIsDark) then
    FDark := EnableDarkMode;
  {$ENDIF}
end;

procedure ApplyThemeToMenuBar(aWnd: PtrUInt);
begin
  {$IFDEF WINDOWS}
  if FDark then DarkenMenuBar(aWnd);
  {$ENDIF}
end;

end.
