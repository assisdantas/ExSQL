unit uexportform;

{$mode ObjFPC}{$H+}

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, uexport;

type
  { Formato e opções de uma exportação. }
  TfrmExport = class(TForm)
  private
    FFormat, FSeparator: TComboBox;
    FLoaded, FAll: TRadioButton;
    FDecimalComma, FHeader, FMark: TCheckBox;
    FTable: TEdit;
    FTableLabel, FSeparatorLabel: TLabel;
    procedure FormatChange(Sender: TObject);
    procedure SeparatorChange(Sender: TObject);
    procedure SaveClick(Sender: TObject);
    function GetAllRows: Boolean;
  public
    { aLoaded: linhas já carregadas. aHasMore: há outras no banco. aCanRepeat: a
      consulta pode ser refeita para buscá-las. }
    constructor CreateFor(const aOptions: TExportOptions; aLoaded: Integer; aHasMore, aCanRepeat: Boolean);
    procedure ReadOptions(var aOptions: TExportOptions);
    property AllRows: Boolean read GetAllRows;
    property FormatBox: TComboBox read FFormat;
    property SeparatorBox: TComboBox read FSeparator;
    property TableEdit: TEdit read FTable;
  end;

implementation

uses
  Buttons, uicons, umessages;

const
  SEPARATORS: array[0..2] of Char = (';', ',', #9);

constructor TfrmExport.CreateFor(const aOptions: TExportOptions; aLoaded: Integer; aHasMore, aCanRepeat: Boolean);
var
  Kind: TExportFormat;
  i: Integer;

  procedure Place(aControl: TControl; aLeft, aTop, aWidth, aHeight: Integer);
  begin
    aControl.Parent := Self;
    aControl.SetBounds(aLeft, aTop, aWidth, aHeight);
  end;

  function AddLabel(const aText: String; aTop: Integer): TLabel;
  begin
    Result := TLabel.Create(Self);
    Result.Caption := aText;
    Place(Result, 12, aTop, 100, 16);
  end;

  function AddCheck(const aText: String; aTop: Integer; aChecked: Boolean): TCheckBox;
  begin
    Result := TCheckBox.Create(Self);
    Result.Caption := aText;
    Result.Checked := aChecked;
    Place(Result, 120, aTop, 300, 19);
  end;

  function AddRadio(const aText: String; aTop: Integer): TRadioButton;
  begin
    Result := TRadioButton.Create(Self);
    Result.Caption := aText;
    Place(Result, 120, aTop, 340, 19);
  end;

  function AddCombo(aTop: Integer; aChange: TNotifyEvent): TComboBox;
  begin
    Result := TComboBox.Create(Self);
    Place(Result, 120, aTop, 200, 23);
    Result.Style := csDropDownList;
    Result.OnChange := aChange;
  end;

  function AddButton(const aText, aIcon: String; aLeft: Integer): TBitBtn;
  begin
    Result := TBitBtn.Create(Self);
    Result.Caption := aText;
    SetButtonIcon(Result, aIcon);
    Place(Result, aLeft, 268, 96, 27);
  end;

begin
  inherited CreateNew(nil);
  Caption := 'Exportar resultado';
  BorderStyle := bsDialog;
  Position := poMainFormCenter;
  SetBounds(0, 0, 470, 305);

  AddLabel('Formato', 16);
  FFormat := AddCombo(12, @FormatChange);
  for Kind := Low(TExportFormat) to High(TExportFormat) do
    FFormat.Items.Add(FORMAT_NAMES[Kind]);
  FFormat.ItemIndex := Ord(aOptions.Format);

  AddLabel('Linhas', 48);
  FLoaded := AddRadio(Format('As %d já carregadas', [aLoaded]), 46);
  FAll := AddRadio('Todas, refazendo a consulta', 68);
  if not aHasMore then
  begin
    FLoaded.Caption := Format('Todas (%d)', [aLoaded]);
    FAll.Visible := False;
  end;
  FAll.Enabled := aHasMore and aCanRepeat;
  FAll.Checked := FAll.Enabled;
  FLoaded.Checked := not FAll.Enabled;

  FSeparatorLabel := AddLabel('Separador', 104);
  FSeparator := AddCombo(100, @SeparatorChange);
  FSeparator.Items.Add('Ponto e vírgula');
  FSeparator.Items.Add('Vírgula');
  FSeparator.Items.Add('Tabulação');
  for i := Low(SEPARATORS) to High(SEPARATORS) do
    if SEPARATORS[i] = aOptions.Separator then FSeparator.ItemIndex := i;
  FDecimalComma := AddCheck('Vírgula como separador decimal', 130, aOptions.DecimalComma);
  FHeader := AddCheck('Nomes das colunas na primeira linha', 152, aOptions.Header);
  FMark := AddCheck('Marca de UTF-8 no início (para o Excel)', 174, aOptions.Mark);

  FTableLabel := AddLabel('Tabela', 212);
  FTable := TEdit.Create(Self);
  Place(FTable, 120, 208, 338, 23);
  FTable.Text := aOptions.TableName;
  FTable.TextHint := 'Nome usado no INSERT';

  AddButton('Exportar...', 'export', 260).OnClick := @SaveClick;
  with AddButton('Cancelar', 'cancel-dialog', 362) do
  begin
    Cancel := True;
    ModalResult := mrCancel;
  end;
  FormatChange(nil);
end;

function TfrmExport.GetAllRows: Boolean;
begin
  Result := FAll.Checked;
end;

procedure TfrmExport.FormatChange(Sender: TObject);
var
  IsCSV, IsSQL: Boolean;
begin
  IsCSV := FFormat.ItemIndex = Ord(efCSV);
  IsSQL := FFormat.ItemIndex = Ord(efSQL);
  FSeparatorLabel.Enabled := IsCSV;
  FSeparator.Enabled := IsCSV;
  FDecimalComma.Enabled := IsCSV;
  FHeader.Enabled := IsCSV;
  FMark.Enabled := IsCSV;
  FTableLabel.Enabled := IsSQL;
  FTable.Enabled := IsSQL;
end;

procedure TfrmExport.SeparatorChange(Sender: TObject);
begin
  { A combinação mais comum; ainda pode ser alterada. }
  FDecimalComma.Checked := FSeparator.ItemIndex = 0;
end;

procedure TfrmExport.ReadOptions(var aOptions: TExportOptions);
begin
  aOptions.Format := TExportFormat(FFormat.ItemIndex);
  aOptions.Separator := SEPARATORS[FSeparator.ItemIndex];
  aOptions.DecimalComma := FDecimalComma.Checked;
  aOptions.Header := FHeader.Checked;
  aOptions.Mark := FMark.Checked;
  aOptions.TableName := Trim(FTable.Text);
end;

procedure TfrmExport.SaveClick(Sender: TObject);
begin
  if FTable.Enabled and (Trim(FTable.Text) = '') then
  begin
    ShowWarning('Informe o nome da tabela.');
    Exit;
  end;
  ModalResult := mrOK;
end;

end.
