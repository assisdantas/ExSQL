unit uicons;

{$mode ObjFPC}{$H+}

{ Ícones do ExSQL. Os desenhos ficam em images\icons; depois de alterar ou criar
  um, execute scripts\icons.ps1 e atualize ICON_NAMES. }

interface

uses
  Classes, Controls, Graphics, ExtCtrls, Buttons;

const
  ICON_NAMES: array[0..91] of String = (
    'about', 'attention', 'autocommit', 'cancel', 'cancel-dialog', 'category', 'clear', 'close', 'column',
    'comment', 'commit', 'conn-copy', 'conn-delete', 'conn-edit', 'conn-new', 'connect', 'connected',
    'connecting', 'connection', 'constraint', 'copy', 'copy-ddl', 'copy-name', 'cut', 'database', 'ddl',
    'delete', 'disconnect', 'execute', 'execute-current', 'execute-script', 'explorer', 'export', 'favorite',
    'favorite-add', 'favorites', 'find', 'find-next', 'find-previous', 'font', 'format', 'function',
    'goto-line', 'grant', 'group', 'history', 'idle', 'indent', 'index', 'insert', 'insert-text', 'key',
    'load-all', 'loading', 'mat-view', 'messages', 'new', 'offline', 'ok', 'open', 'open-table', 'package',
    'paste', 'pending', 'preferences', 'procedure', 'question', 'reconnect', 'redo', 'refresh', 'replace',
    'restore', 'results', 'rollback', 'save', 'save-as', 'schema', 'select', 'sequence', 'snippets',
    'sql-editor', 'synonym', 'table', 'test', 'trash', 'trigger', 'undo', 'unindent', 'update', 'user', 'view',
    'warning');

{ Lista compartilhada por menus, botões e árvore, no tema em uso. }
function Icons: TImageList;
{ -1 se aName for vazio. Um nome desconhecido é erro de programação. }
function IconIndex(const aName: String): Integer;
procedure SetButtonIcon(aButton: TCustomBitBtn; const aName: String);
procedure SetButtonIcon(aButton: TCustomSpeedButton; const aName: String);
{ Usa a versão feita para o tamanho de aImage na escala atual. }
procedure LoadLogo(aImage: TImage);

implementation

uses
  SysUtils, LCLType, utheme;

{$R icons.res}

const
  { Escalas de 100%, 125%, 150% e 200%. }
  SIZES: array[0..3] of Integer = (16, 20, 24, 32);

var
  FIcons: TImageList = nil;

function LoadIcon(const aName: String; aSize: Integer): TCustomBitmap;
var
  Title: String;
begin
  Title := 'ICO_' + UpperCase(StringReplace(aName, '-', '_', [rfReplaceAll])) + '_' + IntToStr(aSize);
  if DarkTheme then Title := Title + 'D';
  Result := TPortableNetworkGraphic.Create;
  try
    Result.LoadFromResourceName(HInstance, Title);
  except
    Result.Free;
    raise;
  end;
end;

function Icons: TImageList;
var
  Images: array[0..High(SIZES)] of TCustomBitmap;
  i, j: Integer;
begin
  if not Assigned(FIcons) then
  begin
    FIcons := TImageList.Create(nil);
    FIcons.Width := SIZES[0];
    FIcons.Height := SIZES[0];
    FIcons.Scaled := True;
    FIcons.RegisterResolutions(SIZES);
    for i := 0 to High(ICON_NAMES) do
    begin
      for j := 0 to High(SIZES) do Images[j] := LoadIcon(ICON_NAMES[i], SIZES[j]);
      FIcons.AddMultipleResolutions(Images);
      for j := 0 to High(SIZES) do Images[j].Free;
    end;
  end;
  Result := FIcons;
end;

function IconIndex(const aName: String): Integer;
begin
  if aName = '' then Exit(-1);
  for Result := 0 to High(ICON_NAMES) do
    if ICON_NAMES[Result] = aName then Exit;
  raise Exception.Create('Ícone desconhecido: ' + aName);
end;

procedure SetButtonIcon(aButton: TCustomBitBtn; const aName: String);
begin
  aButton.Images := Icons;
  aButton.ImageIndex := IconIndex(aName);
end;

procedure SetButtonIcon(aButton: TCustomSpeedButton; const aName: String);
begin
  aButton.Images := Icons;
  aButton.ImageIndex := IconIndex(aName);
end;

procedure LoadLogo(aImage: TImage);
const
  LOGO_SIZES: array[0..7] of Integer = (90, 113, 135, 158, 180, 203, 225, 270);
var
  Source: TPortableNetworkGraphic;
  Size: Integer;
begin
  for Size in LOGO_SIZES do
    if Size >= aImage.Width then Break;
  Source := TPortableNetworkGraphic.Create;
  try
    Source.LoadFromResourceName(HInstance, 'EXSQL_LOGO_' + IntToStr(Size));
    aImage.Picture.Assign(Source);
  finally
    Source.Free;
  end;
end;

finalization
  FIcons.Free;

end.
