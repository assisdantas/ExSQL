unit udarkmode;

{$mode ObjFPC}{$H+}

{ Tema escuro no Windows. A LCL desenha com as cores e os temas do sistema, que
  não têm versão escura para programas comuns. Aqui, dentro do próprio processo,
  essas cores são trocadas e cada controle nativo recebe o tema escuro. O que o
  Windows não oferece escuro (abas, menu, caixas de seleção) é desenhado aqui. }

interface

{ False se o Windows não tiver suporte ou estiver em alto contraste. Chamar antes
  de criar qualquer janela. }
function EnableDarkMode: Boolean;
{ Escurece a barra de menus de um formulário. Chamar depois de criar a janela: a
  LCL guarda o procedimento que encontra nela durante a criação. }
procedure DarkenMenuBar(aWnd: THandle);

implementation

uses
  Windows, SysUtils, Math, Types, CommCtrl, UxTheme;

const
  { Primeira versão do Windows 10 com os recursos usados aqui. }
  MIN_BUILD = 18362;
  WM_UAHDRAWMENU = $0091;
  DARK_FACE = $00302D2B;
  DARK_WINDOW = $00221F1E;
  DARK_TEXT = $00E6E1DD;
  DARK_GRAY = $0099908A;
  DARK_LINE = $004B4643;
  ACCENT = $00F7A86C;
  OBJID_MENU = -3;

type
  TUAHMenu = record
    Menu: HMENU;
    DC: HDC;
    Flags: DWORD;
  end;
  PUAHMenu = ^TUAHMenu;

  TMenuBarInfo = record
    cbSize: DWORD;
    rcBar: TRect;
    Menu: HMENU;
    MenuWnd: HWND;
    Flags: DWORD;
  end;

  { user32 e comctl32 }
  TGetSysColor = function(aIndex: Integer): DWORD; stdcall;
  TGetSysColorBrush = function(aIndex: Integer): HBRUSH; stdcall;
  TCreateWindowExW = function(aExStyle: DWORD; aClass, aName: PWideChar; aStyle: DWORD; X, Y, aWidth, aHeight: Integer;
    aParent: HWND; aMenu: HMENU; aInstance: HINST; aParam: Pointer): HWND; stdcall;

var
  OldGetSysColor: TGetSysColor;
  OldGetSysColorBrush: TGetSysColorBrush;
  OldCreateWindowExW: TCreateWindowExW;
  OldCreatePopupMenu: function: HMENU; stdcall;
  OldDeleteObject: function(aObject: HGDIOBJ): BOOL; stdcall;
  OldOpenThemeData: function(aWnd: HWND; aClass: LPCWSTR): HTHEME; stdcall;
  OldDrawThemeBackground: function(aTheme: HTHEME; aDC: HDC; aPart, aState: Integer; const aRect: TRect; aClip: PRect): HRESULT; stdcall;
  MenuTheme: HTHEME = 0;
  ToolbarTheme: HTHEME = 0;
  AllowDarkModeForWindow: function(aWnd: HWND; aAllow: BOOL): BOOL; stdcall;
  SetPreferredAppMode: function(aMode: Integer): Integer; stdcall;
  FlushMenuThemes: procedure; stdcall;
  SetWindowSubclass: function(aWnd: HWND; aProc: Pointer; aId: UINT_PTR; aData: DWORD_PTR): BOOL; stdcall;
  RemoveWindowSubclass: function(aWnd: HWND; aProc: Pointer; aId: UINT_PTR): BOOL; stdcall;
  DefSubclassProc: function(aWnd: HWND; aMsg: UINT; aW: WPARAM; aL: LPARAM): LRESULT; stdcall;
  DwmSetWindowAttribute: function(aWnd: HWND; aAttribute: DWORD; aValue: Pointer; aSize: DWORD): HRESULT; stdcall;
  { Pincéis de uso permanente, como os do sistema. }
  Brushes: array[0..31] of HBRUSH;

function GetMenuBarInfo(aWnd: HWND; aObject, aItem: LONG; var aInfo: TMenuBarInfo): BOOL; stdcall; external 'user32';

{ Cores do sistema }

function DarkColor(aIndex: Integer; out aColor: DWORD): Boolean;
begin
  Result := True;
  case aIndex of
    COLOR_WINDOW, COLOR_APPWORKSPACE: aColor := DARK_WINDOW;
    COLOR_BTNFACE, COLOR_MENU, COLOR_MENUBAR, COLOR_SCROLLBAR, COLOR_ACTIVEBORDER, COLOR_INACTIVEBORDER: aColor := DARK_FACE;
    COLOR_WINDOWTEXT, COLOR_BTNTEXT, COLOR_MENUTEXT, COLOR_INFOTEXT: aColor := DARK_TEXT;
    COLOR_HIGHLIGHT: aColor := $008C5A32;
    COLOR_HIGHLIGHTTEXT: aColor := $00FFFFFF;
    COLOR_MENUHILIGHT: aColor := $00634A3A;
    COLOR_GRAYTEXT: aColor := DARK_GRAY;
    COLOR_BTNSHADOW: aColor := DARK_LINE;
    COLOR_BTNHIGHLIGHT, COLOR_3DLIGHT: aColor := $00443F3C;
    COLOR_3DDKSHADOW: aColor := $00181615;
    COLOR_WINDOWFRAME: aColor := $00665E5A;
    COLOR_INFOBK: aColor := $003D3835;
    COLOR_HOTLIGHT: aColor := ACCENT;
    else Result := False;
  end;
end;

function NewGetSysColor(aIndex: Integer): DWORD; stdcall;
begin
  if not DarkColor(aIndex, Result) then Result := OldGetSysColor(aIndex);
end;

function NewGetSysColorBrush(aIndex: Integer): HBRUSH; stdcall;
var
  Color: DWORD;
begin
  if (aIndex < 0) or (aIndex > High(Brushes)) or not DarkColor(aIndex, Color) then Exit(OldGetSysColorBrush(aIndex));
  if Brushes[aIndex] = 0 then Brushes[aIndex] := CreateSolidBrush(Color);
  Result := Brushes[aIndex];
end;

{ A LCL apaga pincéis do sistema depois de usar, o que normalmente não tem
  efeito. Os daqui são compartilhados e precisam continuar válidos. }
function NewDeleteObject(aObject: HGDIOBJ): BOOL; stdcall;
var
  i: Integer;
begin
  if aObject <> 0 then
    for i := 0 to High(Brushes) do
      if Brushes[i] = aObject then Exit(True);
  Result := OldDeleteObject(aObject);
end;

{ Temas usados pela LCL para desenhar grades, árvore e barras. A versão escura de
  cada um fica em um lugar diferente; menu e barra de ferramentas já seguem o
  modo do programa. }
function NewOpenThemeData(aWnd: HWND; aClass: LPCWSTR): HTHEME; stdcall;
var
  Kind, Prefix: UnicodeString;
begin
  Kind := UnicodeString(aClass);
  if Pos('::', Kind) > 0 then Delete(Kind, 1, Pos('::', Kind) + 1);
  Prefix := 'DarkMode_Explorer::';
  if SameText(Kind, 'header') then
    Prefix := 'DarkMode_ItemsView::'
  else if SameText(Kind, 'combobox') or SameText(Kind, 'edit') then
    Prefix := 'DarkMode_CFD::'
  else if SameText(Kind, 'menu') or SameText(Kind, 'toolbar') then
    Prefix := '';
  Result := OldOpenThemeData(aWnd, PWideChar(Prefix + Kind));
  if SameText(Kind, 'menu') then MenuTheme := Result;
  if SameText(Kind, 'toolbar') then ToolbarTheme := Result;
end;

function NewGetThemeSysColor(aTheme: HTHEME; aIndex: Integer): COLORREF; stdcall;
begin
  Result := NewGetSysColor(aIndex);
end;

{ Desenho }

procedure Fill(aDC: HDC; const aRect: TRect; aColor: DWORD);
var
  Brush: HBRUSH;
begin
  Brush := CreateSolidBrush(aColor);
  FillRect(aDC, aRect, Brush);
  DeleteObject(Brush);
end;

procedure DrawLabel(aWnd: HWND; aDC: HDC; aRect: TRect; const aText: UnicodeString; aColor: DWORD; aFlags: UINT);
var
  Font: HGDIOBJ;
begin
  Font := SelectObject(aDC, HGDIOBJ(SendMessageW(aWnd, WM_GETFONT, 0, 0)));
  SetBkMode(aDC, TRANSPARENT);
  SetTextColor(aDC, aColor);
  DrawTextW(aDC, PWideChar(aText), Length(aText), aRect, aFlags);
  SelectObject(aDC, Font);
end;

{ Só o menu suspenso tem versão escura; a barra é pintada aqui. }
function NewDrawThemeBackground(aTheme: HTHEME; aDC: HDC; aPart, aState: Integer; const aRect: TRect; aClip: PRect): HRESULT;
  stdcall;
var
  Brush, Pen: HGDIOBJ;
  Points: array[0..2] of TPoint;
  X, Y, Size: Integer;
begin
  Result := S_OK;
  if (aTheme = MenuTheme) and (aPart in [MENU_POPUPBACKGROUND, MENU_POPUPGUTTER]) then
    Fill(aDC, aRect, DARK_FACE)
  else if (aTheme = MenuTheme) and (aPart = MENU_POPUPSEPARATOR) then
  begin
    Y := (aRect.Top + aRect.Bottom) div 2;
    Fill(aDC, Types.Rect(aRect.Left, Y, aRect.Right, Y + 1), DARK_LINE);
  end
  else if (aTheme = ToolbarTheme) and (aPart = TP_SEPARATOR) then
  begin
    X := (aRect.Left + aRect.Right) div 2;
    Fill(aDC, Types.Rect(X, aRect.Top + 3, X + 1, aRect.Bottom - 3), DARK_LINE);
  end
  else if (aTheme = ToolbarTheme) and (aPart = TP_SPLITBUTTONDROPDOWN) then
  begin
    { O tema escuro não traz a seta. }
    if aState <> TS_NORMAL then Result := OldDrawThemeBackground(aTheme, aDC, aPart, aState, aRect, aClip);
    Size := Max(2, (aRect.Right - aRect.Left) div 4);
    X := (aRect.Left + aRect.Right) div 2;
    Y := (aRect.Top + aRect.Bottom - Size) div 2;
    Points[0] := Types.Point(X - Size, Y);
    Points[1] := Types.Point(X + Size, Y);
    Points[2] := Types.Point(X, Y + Size);
    if aState = TS_DISABLED then
      Brush := CreateSolidBrush(DARK_GRAY)
    else
      Brush := CreateSolidBrush(DARK_TEXT);
    Brush := SelectObject(aDC, Brush);
    Pen := SelectObject(aDC, GetStockObject(NULL_PEN));
    Polygon(aDC, Points[0], 3);
    SelectObject(aDC, Pen);
    DeleteObject(SelectObject(aDC, Brush));
  end
  else if (aTheme <> MenuTheme) or not (aPart in [MENU_BARBACKGROUND, MENU_BARITEM]) then
    Result := OldDrawThemeBackground(aTheme, aDC, aPart, aState, aRect, aClip)
  else if aPart = MENU_BARBACKGROUND then
    Fill(aDC, aRect, DARK_FACE)
  else if aState in [MBI_HOT, MBI_PUSHED] then
    Fill(aDC, aRect, DARK_LINE);
end;

{ Vários temas não têm cor de texto para o modo escuro. A do tema só serve para
  saber se o item está desabilitado: aí ela é um cinza médio. }
function NewDrawThemeText(aTheme: HTHEME; aDC: HDC; aPart, aState: Integer; aText: LPCWSTR; aCount: Integer;
  aFlags, aFlags2: DWORD; const aRect: TRect): HRESULT; stdcall;
var
  Color, Previous: COLORREF;
  Mode, Level: Integer;
  Area: TRect;
begin
  Color := 0;
  Level := 0;
  if GetThemeColor(aTheme, aPart, aState, TMT_TEXTCOLOR, Color) = S_OK then
    Level := (GetRValue(Color) + GetGValue(Color) + GetBValue(Color)) div 3;
  Color := DARK_TEXT;
  if (aFlags2 and DTT_GRAYED <> 0) or ((Level > $50) and (Level < $C0)) then Color := DARK_GRAY;
  Area := aRect;
  Mode := SetBkMode(aDC, TRANSPARENT);
  Previous := SetTextColor(aDC, Color);
  DrawTextW(aDC, aText, aCount, Area, aFlags);
  SetTextColor(aDC, Previous);
  SetBkMode(aDC, Mode);
  Result := S_OK;
end;

function WindowText(aWnd: HWND): UnicodeString;
begin
  Result := '';
  SetLength(Result, GetWindowTextLengthW(aWnd));
  if Result <> '' then GetWindowTextW(aWnd, PWideChar(Result), Length(Result) + 1);
end;

procedure PaintTabs(aWnd: HWND; aDC: HDC);
var
  Client, Page, Item: TRect;
  Info: TTCITEMW;
  Text: array[0..255] of WideChar;
  Images: HIMAGELIST;
  i, Current, ImageWidth, ImageHeight: Integer;
begin
  GetClientRect(aWnd, Client);
  Page := Client;
  SendMessageW(aWnd, TCM_ADJUSTRECT, 0, LPARAM(@Page));
  { A página é uma janela filha e se desenha sozinha. }
  ExcludeClipRect(aDC, Page.Left, Page.Top, Page.Right, Page.Bottom);
  Fill(aDC, Client, DARK_FACE);
  Current := SendMessageW(aWnd, TCM_GETCURSEL, 0, 0);
  Images := HIMAGELIST(SendMessageW(aWnd, TCM_GETIMAGELIST, 0, 0));
  for i := 0 to SendMessageW(aWnd, TCM_GETITEMCOUNT, 0, 0) - 1 do
  begin
    if SendMessageW(aWnd, TCM_GETITEMRECT, i, LPARAM(@Item)) = 0 then Continue;
    Info := Default(TTCITEMW);
    Info.mask := TCIF_TEXT or TCIF_IMAGE;
    Info.pszText := @Text[0];
    Info.cchTextMax := Length(Text);
    Text[0] := #0;
    SendMessageW(aWnd, TCM_GETITEMW, i, LPARAM(@Info));
    if i = Current then
    begin
      Fill(aDC, Item, DARK_WINDOW);
      Fill(aDC, Types.Rect(Item.Left, Item.Top, Item.Right, Item.Top + 2), ACCENT);
    end
    else
      Fill(aDC, Types.Rect(Item.Right - 1, Item.Top + 4, Item.Right, Item.Bottom - 4), DARK_LINE);
    Inc(Item.Left, 6);
    if (Images <> 0) and (Info.iImage >= 0) then
    begin
      ImageWidth := 0;
      ImageHeight := 0;
      ImageList_GetIconSize(Images, ImageWidth, ImageHeight);
      ImageList_Draw(Images, Info.iImage, aDC, Item.Left, (Item.Top + Item.Bottom - ImageHeight) div 2, ILD_TRANSPARENT);
      Inc(Item.Left, ImageWidth + 3);
    end;
    DrawLabel(aWnd, aDC, Item, UnicodeString(PWideChar(@Text[0])), DARK_TEXT, DT_SINGLELINE or DT_VCENTER or DT_NOPREFIX);
  end;
end;

procedure PaintGroup(aWnd: HWND; aDC: HDC);
var
  Client, Frame: TRect;
  Size: TSize;
  Text: UnicodeString;
  Font: HGDIOBJ;
  Brush: HBRUSH;
begin
  GetClientRect(aWnd, Client);
  Fill(aDC, Client, DARK_FACE);
  Text := WindowText(aWnd);
  Font := SelectObject(aDC, HGDIOBJ(SendMessageW(aWnd, WM_GETFONT, 0, 0)));
  Size := Default(TSize);
  GetTextExtentPoint32W(aDC, 'X', 1, Size);
  Frame := Client;
  Frame.Top := Size.cy div 2;
  Brush := CreateSolidBrush(DARK_LINE);
  FrameRect(aDC, Frame, Brush);
  DeleteObject(Brush);
  GetTextExtentPoint32W(aDC, PWideChar(Text), Length(Text), Size);
  SelectObject(aDC, Font);
  if Text = '' then Exit;
  Fill(aDC, Types.Rect(7, 0, 11 + Size.cx, Size.cy), DARK_FACE);
  DrawLabel(aWnd, aDC, Types.Rect(9, 0, 11 + Size.cx, Size.cy), Text, DARK_TEXT, DT_SINGLELINE);
end;

procedure PaintCheck(aWnd: HWND; aDC: HDC);
var
  Client, Glyph: TRect;
  Size: TSize;
  Theme: HTHEME;
  Part, State, Flags: Integer;
  Color: DWORD;
begin
  GetClientRect(aWnd, Client);
  Fill(aDC, Client, DARK_FACE);
  Part := BP_CHECKBOX;
  if (GetWindowLongPtrW(aWnd, GWL_STYLE) and $F) in [BS_RADIOBUTTON, BS_AUTORADIOBUTTON] then Part := BP_RADIOBUTTON;
  { Os estados vão de quatro em quatro: normal, sob o mouse, pressionado e
    desabilitado. }
  State := 1;
  if (SendMessageW(aWnd, BM_GETSTATE, 0, 0) and BST_PUSHED) <> 0 then State := 3;
  Color := DARK_TEXT;
  if not IsWindowEnabled(aWnd) then
  begin
    State := 4;
    Color := DARK_GRAY;
  end;
  Inc(State, 4 * SendMessageW(aWnd, BM_GETCHECK, 0, 0));
  Theme := UxTheme.OpenThemeData(aWnd, 'Button');
  if Theme = 0 then Exit;
  Size := Default(TSize);
  GetThemePartSize(Theme, aDC, Part, State, nil, TS_DRAW, Size);
  Glyph := Types.Bounds(0, (Client.Bottom - Size.cy) div 2, Size.cx, Size.cy);
  DrawThemeBackground(Theme, aDC, Part, State, Glyph, nil);
  CloseThemeData(Theme);
  Client.Left := Size.cx + 4;
  Flags := DT_SINGLELINE or DT_VCENTER;
  if (SendMessageW(aWnd, WM_QUERYUISTATE, 0, 0) and UISF_HIDEACCEL) <> 0 then Flags := Flags or DT_HIDEPREFIX;
  DrawLabel(aWnd, aDC, Client, WindowText(aWnd), Color, Flags);
  if (GetFocus = aWnd) and ((SendMessageW(aWnd, WM_QUERYUISTATE, 0, 0) and UISF_HIDEFOCUS) = 0) then
  begin
    SetTextColor(aDC, DARK_TEXT);
    DrawFocusRect(aDC, Client);
  end;
end;

{ Fundo da barra de status; os painéis são desenhados pelo dono. }
procedure PaintStatus(aWnd: HWND; aDC: HDC);
var
  Client: TRect;
  Item: TDrawItemStruct;
  i: Integer;
begin
  GetClientRect(aWnd, Client);
  Fill(aDC, Client, DARK_FACE);
  Item := Default(TDrawItemStruct);
  Item.CtlID := GetDlgCtrlID(aWnd);
  Item.hwndItem := aWnd;
  Item.hDC := aDC;
  for i := 0 to SendMessageW(aWnd, SB_GETPARTS, 0, 0) - 1 do
  begin
    Item.itemID := i;
    SendMessageW(aWnd, SB_GETRECT, i, LPARAM(@Item.rcItem));
    SendMessageW(GetParent(aWnd), WM_DRAWITEM, Item.CtlID, LPARAM(@Item));
  end;
end;

const
  ID_TABS = 1;
  ID_GROUP = 2;
  ID_CHECK = 3;
  ID_LIST = 4;
  ID_FORM = 5;
  ID_STATUS = 6;
  ID_COMBO = 7;

function PaintedProc(aWnd: HWND; aMsg: UINT; aW: WPARAM; aL: LPARAM; aId: UINT_PTR; aData: DWORD_PTR): LRESULT; stdcall;
var
  Paint: TPaintStruct;
  DC: HDC;
begin
  case aMsg of
    WM_PAINT, WM_PRINTCLIENT:
      begin
        { A LCL envia WM_PAINT já com o destino. }
        DC := HDC(aW);
        if DC = 0 then DC := BeginPaint(aWnd, Paint);
        case aId of
          ID_TABS: PaintTabs(aWnd, DC);
          ID_GROUP: PaintGroup(aWnd, DC);
          ID_STATUS: PaintStatus(aWnd, DC);
          else PaintCheck(aWnd, DC);
        end;
        if aW = 0 then EndPaint(aWnd, Paint);
        Exit(0);
      end;
    WM_ERASEBKGND: Exit(1);
    WM_NCDESTROY: RemoveWindowSubclass(aWnd, @PaintedProc, aId);
  end;
  Result := DefSubclassProc(aWnd, aMsg, aW, aL);
  { Nestas mensagens o controle se desenha sem passar por WM_PAINT. }
  case aMsg of
    BM_SETCHECK, BM_SETSTATE, WM_ENABLE, WM_SETTEXT, WM_SETFOCUS, WM_KILLFOCUS, WM_MOUSEMOVE, WM_MOUSELEAVE,
    WM_LBUTTONDOWN, WM_LBUTTONUP, WM_UPDATEUISTATE, TCM_SETCURSEL:
      if (aId <> ID_GROUP) or (aMsg = WM_ENABLE) or (aMsg = WM_SETTEXT) then InvalidateRect(aWnd, nil, False);
  end;
end;

{ O título das colunas usa sempre texto preto; a cor é trocada ao desenhar. }
function ListProc(aWnd: HWND; aMsg: UINT; aW: WPARAM; aL: LPARAM; aId: UINT_PTR; aData: DWORD_PTR): LRESULT; stdcall;
var
  Draw: PNMCustomDraw;
begin
  if (aMsg = WM_NOTIFY) and (PNMHdr(aL)^.code = UINT(NM_CUSTOMDRAW)) then
  begin
    Draw := PNMCustomDraw(aL);
    if Draw^.dwDrawStage = CDDS_PREPAINT then Exit(CDRF_NOTIFYITEMDRAW);
    if Draw^.dwDrawStage = CDDS_ITEMPREPAINT then
    begin
      SetTextColor(Draw^.hdc, DARK_TEXT);
      Exit(CDRF_DODEFAULT);
    end;
  end;
  if aMsg = WM_NCDESTROY then RemoveWindowSubclass(aWnd, @ListProc, aId);
  Result := DefSubclassProc(aWnd, aMsg, aW, aL);
end;

{ A lista suspensa pergunta as cores à caixa que a abriu. }
function ComboProc(aWnd: HWND; aMsg: UINT; aW: WPARAM; aL: LPARAM; aId: UINT_PTR; aData: DWORD_PTR): LRESULT; stdcall;
begin
  if aMsg = WM_CTLCOLORLISTBOX then
  begin
    SetTextColor(HDC(aW), DARK_TEXT);
    SetBkColor(HDC(aW), DARK_WINDOW);
    Exit(LRESULT(NewGetSysColorBrush(COLOR_WINDOW)));
  end;
  if aMsg = WM_NCDESTROY then RemoveWindowSubclass(aWnd, @ComboProc, aId);
  Result := DefSubclassProc(aWnd, aMsg, aW, aL);
end;

function MenuBarRect(aWnd: HWND; out aRect: TRect): Boolean;
var
  Info: TMenuBarInfo;
  Window: TRect;
begin
  Info := Default(TMenuBarInfo);
  Info.cbSize := SizeOf(Info);
  Result := GetMenuBarInfo(aWnd, OBJID_MENU, 0, Info);
  if not Result then Exit;
  GetWindowRect(aWnd, Window);
  aRect := Info.rcBar;
  OffsetRect(aRect, -Window.Left, -Window.Top);
end;

{ Fundo da barra de menus e a linha clara que o Windows traça abaixo dela. }
function FormProc(aWnd: HWND; aMsg: UINT; aW: WPARAM; aL: LPARAM; aId: UINT_PTR; aData: DWORD_PTR): LRESULT; stdcall;
var
  Bar: TRect;
  DC: HDC;
begin
  if (aMsg = WM_UAHDRAWMENU) and MenuBarRect(aWnd, Bar) then
  begin
    Fill(PUAHMenu(aL)^.DC, Bar, DARK_FACE);
    Exit(0);
  end;
  if aMsg = WM_NCDESTROY then RemoveWindowSubclass(aWnd, @FormProc, aId);
  Result := DefSubclassProc(aWnd, aMsg, aW, aL);
  if ((aMsg = WM_NCPAINT) or (aMsg = WM_NCACTIVATE)) and (GetMenu(aWnd) <> 0) and MenuBarRect(aWnd, Bar) then
  begin
    DC := GetWindowDC(aWnd);
    Fill(DC, Types.Rect(Bar.Left, Bar.Bottom, Bar.Right, Bar.Bottom + 2), DARK_FACE);
    ReleaseDC(aWnd, DC);
  end;
end;

procedure DarkenMenuBar(aWnd: THandle);
begin
  SetWindowSubclass(aWnd, @FormProc, ID_FORM, 0);
  DrawMenuBar(aWnd);
end;

{ Controles }

{ Campo de uma linha ou caixa de seleção. A LCL usa também classes próprias. }
function IsField(aClass: PWideChar; aStyle: DWORD): Boolean;
var
  Kind: UnicodeString;
begin
  Result := False;
  if PtrUInt(aClass) <= $FFFF then Exit;
  Kind := UpperCase(UnicodeString(aClass));
  Result := (Pos('COMBOBOX', Kind) > 0) or ((Kind = 'EDIT') and ((aStyle and ES_MULTILINE) = 0));
end;

procedure StyleWindow(aWnd: HWND);
var
  Name: array[0..63] of WideChar;
  Kind: UnicodeString;
  Style: DWORD;
  Header: HWND;
  Enabled: BOOL;
  Combo: TComboBoxInfo;
begin
  Name[0] := #0;
  GetClassNameW(aWnd, @Name[0], Length(Name));
  Kind := UpperCase(UnicodeString(PWideChar(@Name[0])));
  Style := DWORD(GetWindowLongPtrW(aWnd, GWL_STYLE));
  AllowDarkModeForWindow(aWnd, True);

  if Kind = 'BUTTON' then
    case Style and $F of
      BS_GROUPBOX: SetWindowSubclass(aWnd, @PaintedProc, ID_GROUP, 0);
      BS_CHECKBOX, BS_AUTOCHECKBOX, BS_RADIOBUTTON, BS_AUTORADIOBUTTON, BS_3STATE, BS_AUTO3STATE:
        SetWindowSubclass(aWnd, @PaintedProc, ID_CHECK, 0);
      else SetWindowTheme(aWnd, 'DarkMode_Explorer', nil);
    end
  else if Kind = 'SYSTABCONTROL32' then
    SetWindowSubclass(aWnd, @PaintedProc, ID_TABS, 0)
  else if IsField(PWideChar(Kind), Style) then
  begin
    SetWindowTheme(aWnd, 'DarkMode_CFD', nil);
    { A lista suspensa é outra janela. }
    Combo := Default(TComboBoxInfo);
    Combo.cbSize := SizeOf(Combo);
    if (Kind <> 'EDIT') and GetComboBoxInfo(aWnd, @Combo) then
    begin
      SetWindowTheme(Combo.hwndList, 'DarkMode_Explorer', nil);
      SetWindowSubclass(aWnd, @ComboProc, ID_COMBO, 0);
    end;
  end
  else if Kind = 'MSCTLS_STATUSBAR32' then
    SetWindowSubclass(aWnd, @PaintedProc, ID_STATUS, 0)
  else
  begin
    SetWindowTheme(aWnd, 'DarkMode_Explorer', nil);
    if Kind = 'SYSLISTVIEW32' then
    begin
      SetWindowSubclass(aWnd, @ListProc, ID_LIST, 0);
      SendMessageW(aWnd, LVM_SETBKCOLOR, 0, DARK_WINDOW);
      SendMessageW(aWnd, LVM_SETTEXTBKCOLOR, 0, DARK_WINDOW);
      SendMessageW(aWnd, LVM_SETTEXTCOLOR, 0, DARK_TEXT);
      Header := HWND(SendMessageW(aWnd, LVM_GETHEADER, 0, 0));
      if Header <> 0 then
      begin
        AllowDarkModeForWindow(Header, True);
        SetWindowTheme(Header, 'DarkMode_ItemsView', nil);
      end;
    end;
  end;

  if ((Style and WS_CHILD) = 0) and ((Style and WS_CAPTION) = WS_CAPTION) then
  begin
    Enabled := True;
    { 20 é o atributo desde a versão 2004; 19, antes dela. }
    if DwmSetWindowAttribute(aWnd, 20, @Enabled, SizeOf(Enabled)) <> S_OK then
      DwmSetWindowAttribute(aWnd, 19, @Enabled, SizeOf(Enabled));
  end;
end;

{ Fundo dos menus suspensos, visível em volta dos separadores. }
function NewCreatePopupMenu: HMENU; stdcall;
var
  Info: TMenuInfo;
begin
  Result := OldCreatePopupMenu();
  Info := Default(TMenuInfo);
  Info.cbSize := SizeOf(Info);
  Info.fMask := MIM_BACKGROUND;
  Info.hbrBack := NewGetSysColorBrush(COLOR_MENU);
  SetMenuInfo(Result, @Info);
end;

function NewCreateWindowExW(aExStyle: DWORD; aClass, aName: PWideChar; aStyle: DWORD; X, Y, aWidth, aHeight: Integer;
  aParent: HWND; aMenu: HMENU; aInstance: HINST; aParam: Pointer): HWND; stdcall;
begin
  { A borda em relevo é sempre clara; os campos têm a do próprio tema. }
  if not IsField(aClass, aStyle) then aExStyle := aExStyle and not DWORD(WS_EX_CLIENTEDGE);
  Result := OldCreateWindowExW(aExStyle, aClass, aName, aStyle, X, Y, aWidth, aHeight, aParent, aMenu, aInstance, aParam);
  if Result <> 0 then StyleWindow(Result);
end;

{ Substituição das funções }

{ Troca aOld por aNew na tabela de funções importadas deste executável. Outros
  módulos do processo não são afetados. }
function ReplaceImport(aOld, aNew: Pointer): Boolean;
type
  TImportDescriptor = packed record
    Names, TimeStamp, Forwarder, Module, Thunk: DWORD;
  end;
  PImportDescriptor = ^TImportDescriptor;
var
  Base: PByte;
  Headers: PImageNtHeaders;
  Descriptor: PImportDescriptor;
  Entry: PPointer;
  Protection: DWORD;
begin
  Result := False;
  Base := PByte(HInstance);
  Headers := PImageNtHeaders(Base + PImageDosHeader(Base)^._lfanew);
  Descriptor := PImportDescriptor(Base + Headers^.OptionalHeader.DataDirectory[IMAGE_DIRECTORY_ENTRY_IMPORT].VirtualAddress);
  while Descriptor^.Module <> 0 do
  begin
    Entry := PPointer(Base + Descriptor^.Thunk);
    while Entry^ <> nil do
    begin
      if Entry^ = aOld then
      begin
        Protection := 0;
        if VirtualProtect(Entry, SizeOf(Pointer), PAGE_READWRITE, @Protection) then
        begin
          Entry^ := aNew;
          VirtualProtect(Entry, SizeOf(Pointer), Protection, @Protection);
          Result := True;
        end;
      end;
      Inc(Entry);
    end;
    Inc(Descriptor);
  end;
end;

function HighContrast: Boolean;
var
  Info: THighContrast;
begin
  Info := Default(THighContrast);
  Info.cbSize := SizeOf(Info);
  Result := SystemParametersInfoW(SPI_GETHIGHCONTRAST, SizeOf(Info), @Info, 0) and ((Info.dwFlags and HCF_HIGHCONTRASTON) <> 0);
end;

function EnableDarkMode: Boolean;
var
  User, Theme, Common, Dwm: HMODULE;
begin
  Result := False;
  if (Win32Platform <> VER_PLATFORM_WIN32_NT) or (Win32BuildNumber < MIN_BUILD) or HighContrast then Exit;
  User := GetModuleHandle('user32.dll');
  Theme := LoadLibrary('uxtheme.dll');
  Common := LoadLibrary('comctl32.dll');
  Dwm := LoadLibrary('dwmapi.dll');
  { Sem nome público; o número é estável desde o Windows 10 1903. }
  Pointer(AllowDarkModeForWindow) := GetProcAddress(Theme, LPCSTR(PtrUInt(133)));
  Pointer(SetPreferredAppMode) := GetProcAddress(Theme, LPCSTR(PtrUInt(135)));
  Pointer(FlushMenuThemes) := GetProcAddress(Theme, LPCSTR(PtrUInt(136)));
  Pointer(SetWindowSubclass) := GetProcAddress(Common, 'SetWindowSubclass');
  Pointer(RemoveWindowSubclass) := GetProcAddress(Common, 'RemoveWindowSubclass');
  Pointer(DefSubclassProc) := GetProcAddress(Common, 'DefSubclassProc');
  Pointer(DwmSetWindowAttribute) := GetProcAddress(Dwm, 'DwmSetWindowAttribute');
  Pointer(OldGetSysColor) := GetProcAddress(User, 'GetSysColor');
  Pointer(OldGetSysColorBrush) := GetProcAddress(User, 'GetSysColorBrush');
  Pointer(OldDeleteObject) := GetProcAddress(GetModuleHandle('gdi32.dll'), 'DeleteObject');
  Pointer(OldCreatePopupMenu) := GetProcAddress(User, 'CreatePopupMenu');
  Pointer(OldCreateWindowExW) := GetProcAddress(User, 'CreateWindowExW');
  if not Assigned(AllowDarkModeForWindow) or not Assigned(SetPreferredAppMode) or not Assigned(FlushMenuThemes) or
     not Assigned(SetWindowSubclass) or not Assigned(RemoveWindowSubclass) or not Assigned(DefSubclassProc) or
     not Assigned(DwmSetWindowAttribute) or not InitThemeLibrary then Exit;

  { Tudo ou nada: com metade do tema, partes da tela ficariam ilegíveis. }
  if not ReplaceImport(Pointer(OldGetSysColor), @NewGetSysColor) or
     not ReplaceImport(Pointer(OldGetSysColorBrush), @NewGetSysColorBrush) or
     not ReplaceImport(Pointer(OldDeleteObject), @NewDeleteObject) or
     not ReplaceImport(Pointer(OldCreatePopupMenu), @NewCreatePopupMenu) or
     not ReplaceImport(Pointer(OldCreateWindowExW), @NewCreateWindowExW) then
  begin
    ReplaceImport(@NewGetSysColor, Pointer(OldGetSysColor));
    ReplaceImport(@NewGetSysColorBrush, Pointer(OldGetSysColorBrush));
    ReplaceImport(@NewDeleteObject, Pointer(OldDeleteObject));
    ReplaceImport(@NewCreatePopupMenu, Pointer(OldCreatePopupMenu));
    Exit;
  end;
  Pointer(OldOpenThemeData) := Pointer(UxTheme.OpenThemeData);
  Pointer(UxTheme.OpenThemeData) := @NewOpenThemeData;
  Pointer(OldDrawThemeBackground) := Pointer(UxTheme.DrawThemeBackground);
  Pointer(UxTheme.DrawThemeBackground) := @NewDrawThemeBackground;
  Pointer(UxTheme.DrawThemeText) := @NewDrawThemeText;
  Pointer(UxTheme.GetThemeSysColor) := @NewGetThemeSysColor;
  SetPreferredAppMode(2);   // sempre escuro
  FlushMenuThemes();
  Result := True;
end;

end.
