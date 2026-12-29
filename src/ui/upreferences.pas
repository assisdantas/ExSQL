unit upreferences;

{$mode ObjFPC}{$H+}

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, Spin, ComCtrls, ActnList, usettings;

type
  { Preferências de execução, histórico e atalhos. }
  TfrmPreferences = class(TForm)
  private
    FSettings: TSettings;
    FActions: TActionList;
    FDefaults: TStrings;
    FMaxRows: TSpinEdit;
    FAutoCommit: TCheckBox;
    FKeepHistory: TCheckBox;
    FHistoryDays: TSpinEdit;
    FList: TListView;
    FKey: TEdit;
    procedure ListSelect(Sender: TObject; Item: TListItem; Selected: Boolean);
    procedure KeyDownCapture(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure KeyPressBlock(Sender: TObject; var Key: Char);
    procedure ClearClick(Sender: TObject);
    procedure ResetClick(Sender: TObject);
    procedure SaveClick(Sender: TObject);
    procedure SetSelected(const aText: String);
    function Duplicated: String;
  public
    { aDefaults: "ação=atalho" para cada ação configurável. }
    constructor CreateFor(aSettings: TSettings; aActions: TActionList; aDefaults: TStrings);
    { Grava em aSettings; devolve False se houver atalho repetido. }
    function Apply: Boolean;
    property HistoryDays: TSpinEdit read FHistoryDays;
    property List: TListView read FList;
    property KeyEdit: TEdit read FKey;
  end;

implementation

uses
  LCLType, LCLProc, Dialogs, Menus;

function CleanCaption(const aText: String): String;
begin
  Result := StringReplace(aText, '&', '', [rfReplaceAll]);
end;

constructor TfrmPreferences.CreateFor(aSettings: TSettings; aActions: TActionList; aDefaults: TStrings);

  function AddLabel(const aText: String; aLeft, aTop: Integer): TLabel;
  begin
    Result := TLabel.Create(Self);
    Result.Parent := Self;
    Result.Caption := aText;
    Result.SetBounds(aLeft, aTop, 300, 16);
  end;

  function AddButton(const aText: String; aLeft, aTop, aWidth: Integer; aClick: TNotifyEvent): TButton;
  begin
    Result := TButton.Create(Self);
    Result.Parent := Self;
    Result.Caption := aText;
    Result.SetBounds(aLeft, aTop, aWidth, 25);
    Result.OnClick := aClick;
  end;

var
  i: Integer;
  Current: TAction;
  Item: TListItem;
begin
  inherited CreateNew(nil);
  FSettings := aSettings;
  FActions := aActions;
  FDefaults := aDefaults;
  Caption := 'Preferências';
  BorderStyle := bsDialog;
  Position := poMainFormCenter;
  SetBounds(0, 0, 460, 528);

  AddLabel('Linhas carregadas por resultado (0 = todas)', 12, 15);
  FMaxRows := TSpinEdit.Create(Self);
  FMaxRows.Parent := Self;
  FMaxRows.SetBounds(340, 11, 108, 23);
  FMaxRows.MaxValue := 10000000;
  FMaxRows.Increment := 100;
  FMaxRows.Value := FSettings.MaxRows;
  FAutoCommit := TCheckBox.Create(Self);
  FAutoCommit.Parent := Self;
  FAutoCommit.SetBounds(12, 42, 400, 19);
  FAutoCommit.Caption := 'Ativar autocommit nas novas abas';
  FAutoCommit.Checked := FSettings.AutoCommit;

  FKeepHistory := TCheckBox.Create(Self);
  FKeepHistory.Parent := Self;
  FKeepHistory.SetBounds(12, 70, 400, 19);
  FKeepHistory.Caption := 'Registrar as execuções no histórico';
  FKeepHistory.Checked := FSettings.KeepHistory;
  AddLabel('Excluir do histórico após (dias; 0 = nunca)', 12, 101);
  FHistoryDays := TSpinEdit.Create(Self);
  FHistoryDays.Parent := Self;
  FHistoryDays.SetBounds(340, 97, 108, 23);
  FHistoryDays.MaxValue := 36500;
  FHistoryDays.Increment := 30;
  FHistoryDays.Value := FSettings.HistoryDays;

  AddLabel('Atalhos', 12, 132);
  FList := TListView.Create(Self);
  FList.Parent := Self;
  FList.SetBounds(12, 152, 436, 288);
  FList.ViewStyle := vsReport;
  FList.ReadOnly := True;
  FList.RowSelect := True;
  FList.HideSelection := False;
  FList.Columns.Add.Caption := 'Ação';
  FList.Columns[0].Width := 270;
  FList.Columns.Add.Caption := 'Atalho';
  FList.Columns[1].Width := 140;
  FList.OnSelectItem := @ListSelect;
  for i := 0 to FActions.ActionCount - 1 do
  begin
    Current := TAction(FActions.Actions[i]);
    Item := FList.Items.Add;
    Item.Caption := CleanCaption(Current.Caption);
    Item.SubItems.Add(FSettings.GetShortCut(Current.Name, FDefaults.Values[Current.Name]));
    Item.Data := Current;
  end;

  AddLabel('Pressione o novo atalho:', 12, 454).Width := 150;
  FKey := TEdit.Create(Self);
  FKey.Parent := Self;
  FKey.SetBounds(170, 450, 120, 23);
  FKey.OnKeyDown := @KeyDownCapture;
  FKey.OnKeyPress := @KeyPressBlock;
  FKey.Enabled := False;
  AddButton('Limpar', 298, 449, 65, @ClearClick);
  AddButton('Restaurar', 368, 449, 80, @ResetClick);
  AddButton('Salvar', 290, 491, 75, @SaveClick);
  AddButton('Cancelar', 373, 491, 75, nil).ModalResult := mrCancel;
end;

procedure TfrmPreferences.ListSelect(Sender: TObject; Item: TListItem; Selected: Boolean);
begin
  FKey.Enabled := Assigned(FList.Selected);
  if Assigned(FList.Selected) then
    FKey.Text := FList.Selected.SubItems[0]
  else
    FKey.Text := '';
end;

procedure TfrmPreferences.SetSelected(const aText: String);
begin
  if not Assigned(FList.Selected) then Exit;
  FList.Selected.SubItems[0] := aText;
  FKey.Text := aText;
end;

procedure TfrmPreferences.KeyDownCapture(Sender: TObject; var Key: Word; Shift: TShiftState);
var
  IsFunctionKey: Boolean;
begin
  { Tab sem modificador continua servindo para navegar. }
  if (Key = VK_TAB) and (Shift = []) then Exit;
  IsFunctionKey := (Key >= VK_F1) and (Key <= VK_F24);
  { Uma letra sozinha impediria a digitação no editor. }
  if not (Key in [VK_CONTROL, VK_SHIFT, VK_MENU, VK_LWIN, VK_RWIN]) and
     (IsFunctionKey or (ssCtrl in Shift) or (ssAlt in Shift)) then
    SetSelected(ShortCutToText(ShortCut(Key, Shift)));
  Key := 0;
end;

procedure TfrmPreferences.KeyPressBlock(Sender: TObject; var Key: Char);
begin
  Key := #0;
end;

procedure TfrmPreferences.ClearClick(Sender: TObject);
begin
  SetSelected('');
end;

procedure TfrmPreferences.ResetClick(Sender: TObject);
var
  i: Integer;
begin
  for i := 0 to FList.Items.Count - 1 do
    FList.Items[i].SubItems[0] := FDefaults.Values[TAction(FList.Items[i].Data).Name];
  ListSelect(nil, nil, False);
end;

function TfrmPreferences.Duplicated: String;
var
  i, j: Integer;
begin
  Result := '';
  for i := 0 to FList.Items.Count - 1 do
    for j := i + 1 to FList.Items.Count - 1 do
      if (FList.Items[i].SubItems[0] <> '') and (FList.Items[i].SubItems[0] = FList.Items[j].SubItems[0]) then
        Exit(Format('%s está em "%s" e "%s".',
          [FList.Items[i].SubItems[0], FList.Items[i].Caption, FList.Items[j].Caption]));
end;

function TfrmPreferences.Apply: Boolean;
var
  i: Integer;
  ActionName, Value: String;
begin
  Result := Duplicated = '';
  if not Result then Exit;
  FSettings.MaxRows := FMaxRows.Value;
  FSettings.AutoCommit := FAutoCommit.Checked;
  FSettings.KeepHistory := FKeepHistory.Checked;
  FSettings.HistoryDays := FHistoryDays.Value;
  FSettings.ClearShortCuts;
  for i := 0 to FList.Items.Count - 1 do
  begin
    ActionName := TAction(FList.Items[i].Data).Name;
    Value := FList.Items[i].SubItems[0];
    if Value <> FDefaults.Values[ActionName] then
      FSettings.SetShortCut(ActionName, Value);
  end;
end;

procedure TfrmPreferences.SaveClick(Sender: TObject);
begin
  if Apply then
    ModalResult := mrOK
  else
    MessageDlg('ExSQL', 'Atalho repetido: ' + Duplicated, mtWarning, [mbOk], 0, mbOk);
end;

end.
