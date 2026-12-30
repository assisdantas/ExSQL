unit usavedsqlform;

{$mode ObjFPC}{$H+}

interface

uses
  Classes, SysUtils, Contnrs, Forms, Controls, Graphics, StdCtrls, Buttons, usavedsql;

type
  TSavedAction = (saNone, saInsert, saRun);

  { Consultas favoritas ou snippets: lista à esquerda, edição à direita. }
  TfrmSavedSQL = class(TForm)
  private
    FKind: TSavedKind;
    FItems: TObjectList;
    FItem: TSavedSQL;          // em edição; Code = 0 se for novo
    FDefaultScope: Integer;
    FAction: TSavedAction;
    FSearch, FName, FAbbreviation: TEdit;
    FList: TListBox;
    FScope: TComboBox;
    FText: TMemo;
    FInsert, FRun, FDelete: TBitBtn;
    procedure ListDrawItem(Control: TWinControl; Index: Integer; ARect: TRect; State: TOwnerDrawState);
    procedure ListClick(Sender: TObject);
    procedure ListDblClick(Sender: TObject);
    procedure SearchChange(Sender: TObject);
    procedure NewClick(Sender: TObject);
    procedure SaveClick(Sender: TObject);
    procedure DeleteClick(Sender: TObject);
    procedure InsertClick(Sender: TObject);
    procedure RunClick(Sender: TObject);
    procedure QueryClose(Sender: TObject; var CanClose: Boolean);
    procedure FillList(aCode: Int64);
    procedure EditItem(aItem: TSavedSQL);
    procedure ReadFields(aItem: TSavedSQL);
    function Changed: Boolean;
    { Pergunta se deve salvar o que foi alterado; False para continuar editando. }
    function LeaveItem: Boolean;
    function Save: Boolean;
  public
    { aScopes: nome e código (em Objects) de cada conexão ou tipo de banco.
      aDefaultScope vale para itens novos. aCanInsert: há um editor aberto. }
    constructor CreateFor(aKind: TSavedKind; aScopes: TStrings; aDefaultScope: Integer; aCanInsert: Boolean);
    destructor Destroy; override;
    property Action: TSavedAction read FAction;
    property Current: TSavedSQL read FItem;
    property List: TListBox read FList;
    property NameEdit: TEdit read FName;
    property AbbreviationEdit: TEdit read FAbbreviation;
    property TextMemo: TMemo read FText;
    property InsertButton: TBitBtn read FInsert;
  end;

{ Pede um nome e grava. aConnCode = 0 vale para todas as conexões. }
function SaveFavorite(const aSQL: String; aConnCode: Integer): Boolean;

implementation

uses
  LCLType, Dialogs, LazUTF8, udbtypes, usqlsecrets, uicons, umessages;

{ Diferente do histórico, aqui o texto é gravado como está. }
function AcceptSecrets(const aSQL: String): Boolean;
var
  Found: Boolean;
begin
  MaskSecrets(aSQL, dbUnknown, Found);
  Result := not Found or Confirm('O texto parece conter uma senha, que ficará gravada sem proteção. ' +
    'Salvar assim mesmo?', 'Salvar');
end;

function SaveFavorite(const aSQL: String; aConnCode: Integer): Boolean;
var
  Item: TSavedSQL;
  Name: String;
begin
  Result := False;
  if Trim(aSQL) = '' then
  begin
    ShowInfo('Não há texto para salvar.');
    Exit;
  end;
  Name := '';
  if not AskText('Nome da consulta:', Name) or not AcceptSecrets(aSQL) then Exit;
  Item := TSavedSQL.Create;
  try
    Item.Kind := skFavorite;
    Item.Name := Name;
    Item.Scope := aConnCode;
    Item.SQL := aSQL;
    try
      SaveSavedSQL(Item);
      Result := True;
    except
      on E: Exception do ShowWarning(E.Message);
    end;
  finally
    Item.Free;
  end;
end;

{ TfrmSavedSQL }

constructor TfrmSavedSQL.CreateFor(aKind: TSavedKind; aScopes: TStrings; aDefaultScope: Integer; aCanInsert: Boolean);
const
  TITLES: array[Boolean] of String = ('Consultas favoritas', 'Snippets');
  ALL_SCOPES: array[Boolean] of String = ('Todas as conexões', 'Todos os bancos');
  SCOPE_LABELS: array[Boolean] of String = ('Conexão', 'Banco');

  function Place(aControl: TControl; aLeft, aTop, aWidth, aHeight: Integer; aAnchors: TAnchors): TControl;
  begin
    aControl.Parent := Self;
    aControl.SetBounds(aLeft, aTop, aWidth, aHeight);
    aControl.Anchors := aAnchors;
    Result := aControl;
  end;

  function AddButton(const aText, aIcon: String; aLeft, aWidth: Integer; aAnchors: TAnchors; aClick: TNotifyEvent): TBitBtn;
  begin
    Result := TBitBtn.Create(Self);
    Result.Caption := aText;
    SetButtonIcon(Result, aIcon);
    Result.OnClick := aClick;
    Place(Result, aLeft, 482, aWidth, 27, aAnchors);
  end;

  procedure AddLabel(const aText: String; aLeft, aTop, aWidth: Integer; aAnchors: TAnchors);
  var
    Item: TLabel;
  begin
    Item := TLabel.Create(Self);
    Item.Caption := aText;
    Item.ShowAccelChar := False;
    Place(Item, aLeft, aTop, aWidth, 16, aAnchors);
  end;

begin
  inherited CreateNew(nil);
  FKind := aKind;
  FDefaultScope := aDefaultScope;
  Caption := TITLES[aKind = skSnippet];
  Position := poMainFormCenter;
  BorderIcons := [biSystemMenu, biMaximize];
  SetBounds(0, 0, 760, 518);
  Constraints.MinWidth := 700;
  Constraints.MinHeight := 380;
  OnCloseQuery := @QueryClose;

  FSearch := TEdit.Create(Self);
  FSearch.TextHint := 'Pesquisar';
  Place(FSearch, 8, 8, 230, 23, [akLeft, akTop]);
  FSearch.OnChange := @SearchChange;
  FList := TListBox.Create(Self);
  Place(FList, 8, 38, 230, 436, [akLeft, akTop, akBottom]);
  FList.Style := lbOwnerDrawFixed;
  FList.ItemHeight := Scale96ToForm(22);
  FList.OnDrawItem := @ListDrawItem;
  FList.OnClick := @ListClick;
  FList.OnDblClick := @ListDblClick;

  AddLabel('Nome', 250, 12, 80, [akLeft, akTop]);
  FName := TEdit.Create(Self);
  Place(FName, 330, 8, 422, 23, [akLeft, akTop, akRight]);
  AddLabel(SCOPE_LABELS[aKind = skSnippet], 250, 42, 80, [akLeft, akTop]);
  FScope := TComboBox.Create(Self);
  Place(FScope, 330, 38, 220, 23, [akLeft, akTop]);
  FScope.Style := csDropDownList;
  FScope.Items.AddObject(ALL_SCOPES[aKind = skSnippet], nil);
  FScope.Items.AddStrings(aScopes);
  FAbbreviation := TEdit.Create(Self);
  FText := TMemo.Create(Self);
  FText.ScrollBars := ssAutoBoth;
  FText.WordWrap := False;
  FText.Font.Name := 'Courier New';
  if aKind = skSnippet then
  begin
    AddLabel('Abreviação', 562, 42, 70, [akLeft, akTop]);
    Place(FAbbreviation, 636, 38, 116, 23, [akLeft, akTop, akRight]);
    Place(FText, 250, 68, 502, 368, [akLeft, akTop, akRight, akBottom]);
    AddLabel('${nome} pede um valor, ${nome:padrão} já sugere um e ${cursor} marca onde o cursor fica.', 250, 440, 502,
      [akLeft, akRight, akBottom]);
    AddLabel('No editor, digite a abreviação e use o atalho de snippets.', 250, 457, 502, [akLeft, akRight, akBottom]);
  end
  else
    Place(FText, 250, 68, 502, 406, [akLeft, akTop, akRight, akBottom]);

  AddButton('&Novo', 'new', 8, 80, [akLeft, akBottom], @NewClick);
  FDelete := AddButton('E&xcluir', 'trash', 94, 88, [akLeft, akBottom], @DeleteClick);
  AddButton('&Salvar', 'save', 250, 84, [akLeft, akBottom], @SaveClick);
  FInsert := AddButton('&Inserir no editor', 'insert-text', 340, 136, [akLeft, akBottom], @InsertClick);
  FInsert.Enabled := aCanInsert;
  FRun := AddButton('&Executar', 'execute', 482, 94, [akLeft, akBottom], @RunClick);
  FRun.Visible := aKind = skFavorite;
  with AddButton('Fechar', 'close', 664, 88, [akRight, akBottom], nil) do
  begin
    Cancel := True;
    ModalResult := mrCancel;
  end;

  FItem := TSavedSQL.Create;
  FItems := LoadSavedSQL(FKind);
  FillList(0);
end;

destructor TfrmSavedSQL.Destroy;
begin
  FItem.Free;
  FItems.Free;
  inherited Destroy;
end;

{ Seleciona aCode, ou o primeiro se não estiver na lista. }
procedure TfrmSavedSQL.FillList(aCode: Int64);
var
  Item: TSavedSQL;
  Content, Search: String;
  i, Index: Integer;
begin
  Search := UTF8LowerCase(Trim(FSearch.Text));
  Index := 0;
  FList.Items.BeginUpdate;
  try
    FList.Items.Clear;
    for i := 0 to FItems.Count - 1 do
    begin
      Item := TSavedSQL(FItems[i]);
      if (Search <> '') and (Pos(Search, UTF8LowerCase(Item.Name + #10 + Item.Abbreviation + #10 + Item.SQL)) = 0) then Continue;
      Content := Item.Name;
      if Item.Abbreviation <> '' then Content := Content + ' (' + Item.Abbreviation + ')';
      if Item.Code = aCode then Index := FList.Items.Count;
      FList.Items.AddObject(Content, Item);
    end;
  finally
    FList.Items.EndUpdate;
  end;
  if FList.Items.Count > 0 then
  begin
    FList.ItemIndex := Index;
    EditItem(TSavedSQL(FList.Items.Objects[Index]));
  end
  else
    EditItem(nil);
end;

{ nil começa um item novo. }
procedure TfrmSavedSQL.EditItem(aItem: TSavedSQL);
begin
  FItem.Free;
  if Assigned(aItem) then
    FItem := aItem.Clone
  else
  begin
    FItem := TSavedSQL.Create;
    FItem.Kind := FKind;
    FItem.Scope := FDefaultScope;
  end;
  FName.Text := FItem.Name;
  FAbbreviation.Text := FItem.Abbreviation;
  FScope.ItemIndex := FScope.Items.IndexOfObject(TObject(PtrInt(FItem.Scope)));
  if FScope.ItemIndex < 0 then FScope.ItemIndex := 0;
  FText.Text := FItem.SQL;
  { O campo pode ajustar quebras de linha; isso não é uma alteração. }
  FItem.SQL := FText.Text;
  FItem.Scope := PtrInt(FScope.Items.Objects[FScope.ItemIndex]);
  FDelete.Enabled := FItem.Code <> 0;
end;

procedure TfrmSavedSQL.ReadFields(aItem: TSavedSQL);
begin
  aItem.Name := Trim(FName.Text);
  aItem.Abbreviation := Trim(FAbbreviation.Text);
  aItem.Scope := PtrInt(FScope.Items.Objects[FScope.ItemIndex]);
  aItem.SQL := FText.Text;
end;

function TfrmSavedSQL.Changed: Boolean;
begin
  Result := (Trim(FName.Text) <> FItem.Name) or (Trim(FAbbreviation.Text) <> FItem.Abbreviation) or
    (FText.Text <> FItem.SQL) or (PtrInt(FScope.Items.Objects[FScope.ItemIndex]) <> FItem.Scope);
end;

function TfrmSavedSQL.Save: Boolean;
var
  Item: TSavedSQL;
begin
  Result := False;
  if not AcceptSecrets(FText.Text) then Exit;
  Item := FItem.Clone;
  try
    ReadFields(Item);
    try
      SaveSavedSQL(Item);
    except
      on E: Exception do
      begin
        ShowWarning(E.Message);
        Exit;
      end;
    end;
    FreeAndNil(FItems);
    FItems := LoadSavedSQL(FKind);
    FillList(Item.Code);
    Result := True;
  finally
    Item.Free;
  end;
end;

function TfrmSavedSQL.LeaveItem: Boolean;
begin
  Result := True;
  if not Changed then Exit;
  case AskToSave('Deseja salvar as alterações em "' + Trim(FName.Text) + '"?') of
    mrYes: Result := Save;
    mrNo: ;
    else Result := False;
  end;
end;

procedure TfrmSavedSQL.ListDrawItem(Control: TWinControl; Index: Integer; ARect: TRect; State: TOwnerDrawState);
const
  ICON_NAMES: array[Boolean] of String = ('favorite', 'snippets');
var
  Style: TTextStyle;
begin
  if Index < 0 then Exit;
  FList.Canvas.Brush.Color := clWindow;
  FList.Canvas.Font.Color := clWindowText;
  if odSelected in State then
  begin
    FList.Canvas.Brush.Color := clHighlight;
    FList.Canvas.Font.Color := clHighlightText;
  end;
  FList.Canvas.FillRect(ARect);
  Icons.DrawForControl(FList.Canvas, ARect.Left + 4, (ARect.Top + ARect.Bottom - Scale96ToForm(16)) div 2,
    IconIndex(ICON_NAMES[FKind = skSnippet]), 16, FList);
  Style := FList.Canvas.TextStyle;
  Style.Layout := tlCenter;
  Style.SingleLine := True;
  Style.EndEllipsis := True;
  ARect.Left := ARect.Left + Scale96ToForm(26);
  FList.Canvas.TextRect(ARect, ARect.Left, ARect.Top, FList.Items[Index], Style);
end;

procedure TfrmSavedSQL.ListClick(Sender: TObject);
var
  Target: TSavedSQL;
  Code: Int64;
  i: Integer;
begin
  if FList.ItemIndex < 0 then Exit;
  Target := TSavedSQL(FList.Items.Objects[FList.ItemIndex]);
  if Target.Code = FItem.Code then Exit;
  Code := Target.Code;
  if not LeaveItem then
  begin
    { Volta à seleção do item em edição; -1 se ele for novo. }
    FList.ItemIndex := -1;
    for i := 0 to FList.Items.Count - 1 do
      if TSavedSQL(FList.Items.Objects[i]).Code = FItem.Code then FList.ItemIndex := i;
    Exit;
  end;
  { Salvar refaz a lista. }
  for i := 0 to FList.Items.Count - 1 do
    if TSavedSQL(FList.Items.Objects[i]).Code = Code then
    begin
      FList.ItemIndex := i;
      EditItem(TSavedSQL(FList.Items.Objects[i]));
      Exit;
    end;
end;

procedure TfrmSavedSQL.ListDblClick(Sender: TObject);
begin
  if FInsert.Enabled and (FList.ItemIndex >= 0) then InsertClick(Sender);
end;

procedure TfrmSavedSQL.SearchChange(Sender: TObject);
begin
  if LeaveItem then FillList(FItem.Code);
end;

procedure TfrmSavedSQL.NewClick(Sender: TObject);
begin
  if not LeaveItem then Exit;
  FList.ItemIndex := -1;
  EditItem(nil);
  if FName.CanFocus then FName.SetFocus;
end;

procedure TfrmSavedSQL.SaveClick(Sender: TObject);
begin
  Save;
end;

procedure TfrmSavedSQL.DeleteClick(Sender: TObject);
begin
  if FItem.Code = 0 then Exit;
  if not Confirm('Excluir "' + FItem.Name + '"?', 'Excluir') then Exit;
  DeleteSavedSQL(FItem.Code);
  FreeAndNil(FItems);
  FItems := LoadSavedSQL(FKind);
  FillList(0);
end;

procedure TfrmSavedSQL.InsertClick(Sender: TObject);
begin
  if (Trim(FText.Text) = '') or not LeaveItem then Exit;
  FAction := saInsert;
  ModalResult := mrOK;
end;

procedure TfrmSavedSQL.RunClick(Sender: TObject);
begin
  if (Trim(FText.Text) = '') or not LeaveItem then Exit;
  FAction := saRun;
  ModalResult := mrOK;
end;

procedure TfrmSavedSQL.QueryClose(Sender: TObject; var CanClose: Boolean);
begin
  { Inserir e Executar já perguntaram. }
  if FAction <> saNone then Exit;
  CanClose := LeaveItem;
  if not CanClose then ModalResult := mrNone;
end;

end.
