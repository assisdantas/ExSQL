unit uhistory;

{$mode ObjFPC}{$H+}

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, Buttons, ExtCtrls, ComCtrls, uhistorystore;

type
  THistoryAction = (haNone, haInsert, haRun);

  { TfrmHistory }

  TfrmHistory = class(TForm)
    btnClear: TBitBtn;
    btnClose: TBitBtn;
    btnCopy: TBitBtn;
    btnDelete: TBitBtn;
    btnFavorite: TBitBtn;
    btnInsert: TBitBtn;
    btnRun: TBitBtn;
    cbbScope: TComboBox;
    cbbStatus: TComboBox;
    edtSearch: TEdit;
    lblInfo: TLabel;
    lvwHistory: TListView;
    mmoSQL: TMemo;
    tmrSearch: TTimer;
    procedure btnClearClick(Sender: TObject);
    procedure btnCopyClick(Sender: TObject);
    procedure btnDeleteClick(Sender: TObject);
    procedure btnFavoriteClick(Sender: TObject);
    procedure btnInsertClick(Sender: TObject);
    procedure btnRunClick(Sender: TObject);
    procedure edtSearchChange(Sender: TObject);
    procedure FilterChange(Sender: TObject);
    procedure lvwHistoryDblClick(Sender: TObject);
    procedure lvwHistorySelectItem(Sender: TObject; Item: TListItem; Selected: Boolean);
  private
    FEntries: THistoryEntries;
    FConnCode: Integer;
    FConnName, FSession: String;
    FAction: THistoryAction;
    FText: String;
    function CurrentIndex: Integer;
    function Scope: THistoryFilter;
    procedure ShowEntry;
  public
    { aConnCode = 0: sem conexão selecionada. aSession = '': sem aba aberta, e
      portanto sem onde inserir. }
    constructor CreateFor(aConnCode: Integer; const aConnName, aSession: String);
    procedure Reload;
    { Execução selecionada; SQL traz só o começo do texto. }
    function Current: THistoryEntry;
    { Pedido do usuário ao fechar, a ser atendido pelo chamador. }
    property Action: THistoryAction read FAction;
    { Texto completo da execução selecionada. }
    property SelectedText: String read FText;
  end;

implementation

{$R *.lfm}

uses
  Clipbrd, StrUtils, udbtypes, usavedsqlform, uicons, umessages;

const
  MAX_ENTRIES = 500;
  STATUS_NAMES: array[THistoryStatus] of String = ('', 'Sucesso', 'Erro', 'Cancelada');

{ TfrmHistory }

constructor TfrmHistory.CreateFor(aConnCode: Integer; const aConnName, aSession: String);
begin
  inherited Create(nil);
  FConnCode := aConnCode;
  FConnName := aConnName;
  FSession := aSession;
  SetButtonIcon(btnInsert, 'insert-text');
  SetButtonIcon(btnRun, 'execute');
  SetButtonIcon(btnCopy, 'copy');
  SetButtonIcon(btnFavorite, 'favorite-add');
  SetButtonIcon(btnDelete, 'trash');
  SetButtonIcon(btnClear, 'clear');
  SetButtonIcon(btnClose, 'close');
  { O objeto guarda o escopo, pois nem todos aparecem sempre. }
  if FSession <> '' then cbbScope.Items.AddObject('Esta aba', TObject(PtrInt(1)));
  if FConnCode <> 0 then cbbScope.Items.AddObject('Conexão ' + FConnName, TObject(PtrInt(2)));
  cbbScope.Items.AddObject('Todas as conexões', TObject(PtrInt(3)));
  cbbScope.ItemIndex := 0;
  if (FSession <> '') and (FConnCode <> 0) then cbbScope.ItemIndex := 1;
  Reload;
end;

function TfrmHistory.CurrentIndex: Integer;
begin
  Result := -1;
  if Assigned(lvwHistory.Selected) then Result := lvwHistory.Selected.Index;
end;

function TfrmHistory.Current: THistoryEntry;
begin
  Result := Default(THistoryEntry);
  if CurrentIndex >= 0 then Result := FEntries[CurrentIndex];
end;

function TfrmHistory.Scope: THistoryFilter;
begin
  Result := Default(THistoryFilter);
  case PtrInt(cbbScope.Items.Objects[cbbScope.ItemIndex]) of
    1: Result.Session := FSession;
    2: Result.ConnCode := FConnCode;
  end;
end;

procedure TfrmHistory.Reload;
var
  Filter: THistoryFilter;
  Item: TListItem;
  i: Integer;
begin
  tmrSearch.Enabled := False;
  Filter := Scope;
  Filter.Text := Trim(edtSearch.Text);
  if cbbStatus.ItemIndex > 0 then Filter.Status := THistoryStatus(cbbStatus.ItemIndex);
  FEntries := LoadHistory(Filter, MAX_ENTRIES);

  lvwHistory.BeginUpdate;
  try
    lvwHistory.Items.Clear;
    for i := 0 to High(FEntries) do
    begin
      Item := lvwHistory.Items.Add;
      Item.Caption := FEntries[i].Started;
      Item.SubItems.Add(STATUS_NAMES[FEntries[i].Status]);
      Item.SubItems.Add(IfThen(FEntries[i].DurationMs >= 0, IntToStr(FEntries[i].DurationMs) + ' ms', ''));
      Item.SubItems.Add(IfThen(FEntries[i].Rows >= 0, IntToStr(FEntries[i].Rows), ''));
      Item.SubItems.Add(FEntries[i].ConnName);
      Item.SubItems.Add(DelSpace1(StringReplace(StringReplace(Trim(FEntries[i].SQL), #13, ' ', [rfReplaceAll]), #10, ' ', [rfReplaceAll])));
    end;
    if lvwHistory.Items.Count > 0 then lvwHistory.Items[0].Selected := True;
  finally
    lvwHistory.EndUpdate;
  end;
  ShowEntry;
end;

procedure TfrmHistory.ShowEntry;
var
  Entry: THistoryEntry;
  Chosen: Boolean;
begin
  Chosen := CurrentIndex >= 0;
  Entry := Current;
  FText := '';
  if Chosen then FText := LoadHistoryText(Entry.Code);
  mmoSQL.Text := FText;

  if not Chosen then
    lblInfo.Caption := 'Nenhuma execução encontrada.'
  else if Entry.Change = hcMasked then
    lblInfo.Caption := 'A senha deste comando não foi gravada. Para usá-lo de novo, insira-o no editor e complete.'
  else if Entry.Change = hcTruncated then
    lblInfo.Caption := 'O texto era grande demais e só o começo foi gravado.'
  else if Entry.ErrorText <> '' then
    lblInfo.Caption := StringReplace(StringReplace(Entry.ErrorText, #13, ' ', [rfReplaceAll]), #10, ' ', [rfReplaceAll])
  else if Length(FEntries) = MAX_ENTRIES then
    lblInfo.Caption := Format('Mostrando as %d execuções mais recentes. Use a pesquisa para achar outras.', [MAX_ENTRIES])
  else
    lblInfo.Caption := '';

  btnInsert.Enabled := Chosen and (FSession <> '');
  btnRun.Enabled := Chosen and (Entry.Change = hcNone) and (Entry.ConnCode <> 0);
  btnFavorite.Enabled := Chosen and (Entry.Change = hcNone);
  btnCopy.Enabled := Chosen;
  btnDelete.Enabled := Chosen;
end;

procedure TfrmHistory.edtSearchChange(Sender: TObject);
begin
  { Espera uma pausa na digitação. }
  tmrSearch.Enabled := False;
  tmrSearch.Enabled := True;
end;

procedure TfrmHistory.FilterChange(Sender: TObject);
begin
  Reload;
end;

procedure TfrmHistory.lvwHistorySelectItem(Sender: TObject; Item: TListItem; Selected: Boolean);
begin
  if Selected then ShowEntry;
end;

procedure TfrmHistory.lvwHistoryDblClick(Sender: TObject);
begin
  if btnInsert.Enabled then btnInsertClick(Sender);
end;

procedure TfrmHistory.btnInsertClick(Sender: TObject);
begin
  FAction := haInsert;
  ModalResult := mrOK;
end;

procedure TfrmHistory.btnRunClick(Sender: TObject);
begin
  FAction := haRun;
  ModalResult := mrOK;
end;

procedure TfrmHistory.btnCopyClick(Sender: TObject);
begin
  Clipboard.AsText := FText;
end;

procedure TfrmHistory.btnFavoriteClick(Sender: TObject);
begin
  SaveFavorite(FText, Current.ConnCode);
end;

procedure TfrmHistory.btnDeleteClick(Sender: TObject);
var
  Index: Integer;
begin
  Index := CurrentIndex;
  if Index < 0 then Exit;
  DeleteHistoryEntry(FEntries[Index].Code);
  Reload;
  if Index >= lvwHistory.Items.Count then Index := lvwHistory.Items.Count - 1;
  if Index >= 0 then lvwHistory.Items[Index].Selected := True;
end;

procedure TfrmHistory.btnClearClick(Sender: TObject);
begin
  if not Confirm('Excluir todo o histórico de "' + cbbScope.Text + '"? A pesquisa e o filtro de resultado ' +
    'não são considerados, e não é possível desfazer.', 'Excluir') then Exit;
  ClearHistory(Scope);
  Reload;
end;

end.
