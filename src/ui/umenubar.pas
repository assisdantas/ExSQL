unit umenubar;

{$mode ObjFPC}{$H+}

{ Contorna um defeito da LCL na barra de menus do Windows. Ao desenhar o primeiro
  item, ela pinta o fundo da barra inteira e conta com o redesenho dos demais, que
  controla com uma marca alternada a cada desenho. Se um desenho for interrompido,
  a marca sai de sincronia, e passar o mouse no primeiro item apaga os outros. }

interface

{ Chamar depois de criar a janela. }
procedure KeepMenuBarItems(aWnd: THandle);

implementation

{$IFDEF WINDOWS}
uses
  Windows;

const
  ID_MENUBAR = 1;
  { Da LCL, em win32wsmenus: 1 = desenhar o primeiro item sem pedir outro desenho. }
  LCL_MARK = 'LCL_MENUREDRAW';

{ Por número: a versão 5 da biblioteca não exporta estes nomes. }
function SetWindowSubclass(aWnd: HWND; aProc: Pointer; aId: UINT_PTR; aData: DWORD_PTR): BOOL; stdcall;
  external 'comctl32' index 410;
function RemoveWindowSubclass(aWnd: HWND; aProc: Pointer; aId: UINT_PTR): BOOL; stdcall; external 'comctl32' index 412;
function DefSubclassProc(aWnd: HWND; aMsg: UINT; aW: WPARAM; aL: LPARAM): LRESULT; stdcall; external 'comctl32' index 413;

{ Impede que o desenho de um item alcance a área dos outros. O restante da barra
  continua sendo pintado junto com o primeiro. }
procedure ProtectOtherItems(aWnd: HWND; const aItem: TDrawItemStruct);
var
  Window, Area: TRect;
  i: Integer;
begin
  GetWindowRect(aWnd, Window);
  for i := 0 to GetMenuItemCount(GetMenu(aWnd)) - 1 do
    if GetMenuItemRect(aWnd, GetMenu(aWnd), i, Area) then
    begin
      OffsetRect(Area, -Window.Left, -Window.Top);
      if not EqualRect(Area, aItem.rcItem) then
        ExcludeClipRect(aItem.hDC, Area.Left, Area.Top, Area.Right, Area.Bottom);
    end;
end;

function MenuBarProc(aWnd: HWND; aMsg: UINT; aW: WPARAM; aL: LPARAM; aId: UINT_PTR; aData: DWORD_PTR): LRESULT; stdcall;
var
  Item: PDrawItemStruct;
  Saved: Integer;
begin
  if aMsg = WM_NCDESTROY then RemoveWindowSubclass(aWnd, @MenuBarProc, aId);
  Item := PDrawItemStruct(aL);
  if (aMsg <> WM_DRAWITEM) or (aW <> 0) or (Item^.CtlType <> ODT_MENU) or (Item^.hwndItem <> GetMenu(aWnd)) then
    Exit(DefSubclassProc(aWnd, aMsg, aW, aL));

  Saved := SaveDC(Item^.hDC);
  SetProp(aWnd, LCL_MARK, 1);
  try
    ProtectOtherItems(aWnd, Item^);
    Result := DefSubclassProc(aWnd, aMsg, aW, aL);
  finally
    SetProp(aWnd, LCL_MARK, 0);
    RestoreDC(Item^.hDC, Saved);
  end;
end;

procedure KeepMenuBarItems(aWnd: THandle);
begin
  SetWindowSubclass(aWnd, @MenuBarProc, ID_MENUBAR, 0);
end;
{$ELSE}
procedure KeepMenuBarItems(aWnd: THandle);
begin
end;
{$ENDIF}

end.
