unit ucocoa;

{$mode ObjFPC}{$H+}

{ Contorna um defeito da LCL no macOS. Quando uma barra de rolagem fixa aparece ou
  some, ela agenda o ajuste do controle e não o cancela se ele for destruído antes;
  o ajuste então usa memória já liberada. }

interface

{ Chamar depois de destruir controles. Ao fechar formulários, é automático. }
procedure DropPendingResize;

implementation

{$IFDEF LCLCOCOA}
uses
  Forms, Controls, CocoaWSScrollers;

type
  TFormWatcher = class
    procedure FormRemoved(Sender: TObject; aForm: TCustomForm);
  end;

var
  Watcher: TFormWatcher;
  { Recebe o ajuste no lugar do controle destruído. O sistema pode usá-lo até o
    fim do programa, por isso não é liberado. }
  Target: TWinControl;

procedure DropPendingResize;
begin
  if Target = nil then Target := TWinControl.Create(nil);
  TCocoaWSScrollerUtil.asyncAdjustSize(Target);
end;

procedure TFormWatcher.FormRemoved(Sender: TObject; aForm: TCustomForm);
begin
  DropPendingResize;
end;

initialization
  Watcher := TFormWatcher.Create;
  Screen.AddHandlerRemoveForm(@Watcher.FormRemoved);

finalization
  Screen.RemoveHandlerRemoveForm(@Watcher.FormRemoved);
  Watcher.Free;
{$ELSE}
procedure DropPendingResize;
begin
end;
{$ENDIF}

end.
