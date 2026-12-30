unit upreferences;

{$mode ObjFPC}{$H+}

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, Spin, ComCtrls, ActnList, usettings;

type
  { Preferências de aparência, execução, histórico e atalhos. }
  TfrmPreferences = class(TForm)
  private
    FSettings: TSettings;
    FActions: TActionList;
    FDefaults: TStrings;
    FTheme: TComboBox;
    FMaxRows: TSpinEdit;
    FAutoCommit: TCheckBox;
    FWarnDestructive: TCheckBox;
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
    property ThemeBox: TComboBox read FTheme;
    property WarnDestructive: TCheckBox read FWarnDestructive;
    property HistoryDays: TSpinEdit read FHistoryDays;
    property List: TListView read FList;
    property KeyEdit: TEdit read FKey;
  end;

implementation

uses
  LCLType, LCLProc, Menus, Buttons, uicons, umessages;

const
  { Na ordem de TThemeMode. }
  THEME_NAMES: array[TThemeMode] of String = ('Igual ao do sistema', 'Claro', 'Escuro');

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

  function AddButton(const aText, aIcon: String; aLeft, aTop, aWidth: Integer; aClick: TNotifyEvent): TBitBtn;
  begin
    Result := TBitBtn.Create(Self);
    SetButtonIcon(Result, aIcon);
    Result.Parent := Self;
    Result.Caption := aText;
    Result.SetBounds(aLeft, aTop, aWidth, 25);
    Result.OnClick := aClick;
  end;

var
  i: Integer;
  Mode: TThemeMode;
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
  SetBounds(0, 0, 460, 590);

  AddLabel('Tema (vale ao abrir o ExSQL de novo)', 12, 15);
  FTheme := TComboBox.Create(Self);
  FTheme.Parent := Self;
  FTheme.SetBounds(288, 11, 160, 23);
  FTheme.Style := csDropDownList;
  for Mode in TThemeMode do FTheme.Items.Add(THEME_NAMES[Mode]);
  FTheme.ItemIndex := Ord(FSettings.Theme);
  {$IFNDEF WINDOWS}
  FTheme.ItemIndex := Ord(tmSystem);
  FTheme.Enabled := False;
  {$ENDIF}

  AddLabel('Linhas carregadas por resultado (0 = todas)', 12, 49);
  FMaxRows := TSpinEdit.Create(Self);
  FMaxRows.Parent := Self;
  FMaxRows.SetBounds(340, 45, 108, 23);
  FMaxRows.MaxValue := 10000000;
  FMaxRows.Increment := 100;
  FMaxRows.Value := FSettings.MaxRows;
  FAutoCommit := TCheckBox.Create(Self);
  FAutoCommit.Parent := Self;
  FAutoCommit.SetBounds(12, 76, 400, 19);
  FAutoCommit.Caption := 'Ativar autocommit nas novas abas';
  FAutoCommit.Checked := FSettings.AutoCommit;

  FWarnDestructive := TCheckBox.Create(Self);
  FWarnDestructive.Parent := Self;
  FWarnDestructive.SetBounds(12, 104, 436, 19);
  FWarnDestructive.Caption := 'Confirmar DROP, TRUNCATE, e DELETE e UPDATE sem WHERE';
  FWarnDestructive.Checked := FSettings.WarnDestructive;

  FKeepHistory := TCheckBox.Create(Self);
  FKeepHistory.Parent := Self;
  FKeepHistory.SetBounds(12, 132, 400, 19);
  FKeepHistory.Caption := 'Registrar as execuções no histórico';
  FKeepHistory.Checked := FSettings.KeepHistory;
  AddLabel('Excluir do histórico após (dias; 0 = nunca)', 12, 163);
  FHistoryDays := TSpinEdit.Create(Self);
  FHistoryDays.Parent := Self;
  FHistoryDays.SetBounds(340, 159, 108, 23);
  FHistoryDays.MaxValue := 36500;
  FHistoryDays.Increment := 30;
  FHistoryDays.Value := FSettings.HistoryDays;

  AddLabel('Atalhos', 12, 194);
  FList := TListView.Create(Self);
  FList.Parent := Self;
  FList.SetBounds(12, 214, 436, 288);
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

  AddLabel('Pressione o novo atalho:', 12, 516).Width := 150;
  FKey := TEdit.Create(Self);
  FKey.Parent := Self;
  FKey.SetBounds(152, 512, 100, 23);
  FKey.OnKeyDown := @KeyDownCapture;
  FKey.OnKeyPress := @KeyPressBlock;
  FKey.Enabled := False;
  AddButton('Limpar', 'clear', 258, 511, 85, @ClearClick);
  AddButton('Restaurar', 'restore', 348, 511, 100, @ResetClick);
  AddButton('Salvar', 'save', 254, 553, 94, @SaveClick);
  AddButton('Cancelar', 'cancel-dialog', 354, 553, 94, nil).ModalResult := mrCancel;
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
  FSettings.Theme := TThemeMode(FTheme.ItemIndex);
  FSettings.MaxRows := FMaxRows.Value;
  FSettings.AutoCommit := FAutoCommit.Checked;
  FSettings.WarnDestructive := FWarnDestructive.Checked;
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
    ShowWarning('Atalho repetido: ' + Duplicated);
end;

end.
