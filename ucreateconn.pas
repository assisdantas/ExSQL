unit ucreateconn;

{$mode ObjFPC}{$H+}

interface

uses
  Classes, SysUtils, StrUtils, Forms, Controls, Graphics, Dialogs, ExtCtrls,
  StdCtrls, Buttons, uconnfactory;

type

  { TfrmCreateConn }

  TfrmCreateConn = class(TForm)
    Button1: TButton;
    Button2: TButton;
    cbbType: TComboBox;
    grpbDatabase: TGroupBox;
    grpbRegister: TGroupBox;
    grpbCredentials: TGroupBox;
    edtName: TLabeledEdit;
    edtHost: TLabeledEdit;
    edtPort: TLabeledEdit;
    edtDatabase: TLabeledEdit;
    edtCharset: TLabeledEdit;
    edtUser: TLabeledEdit;
    edtPassword: TLabeledEdit;
    edtLibrary: TLabeledEdit;
    OpenDialog1: TOpenDialog;
    btnOpenLibrary: TSpeedButton;
    btnOpenDatabase: TSpeedButton;
    procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure btnOpenLibraryClick(Sender: TObject);
    procedure btnOpenDatabaseClick(Sender: TObject);
    procedure cbbTypeChange(Sender: TObject);
    procedure FormHide(Sender: TObject);
    procedure FormShow(Sender: TObject);
  private
    procedure OpenFile(EditBox: TLabeledEdit);
    procedure SaveConn;
    procedure ClearAllFields;
    procedure FormClearFields(Container: TGroupBox);
    function HasEmptyField(Container: TGroupBox): Boolean;
  public
    Editing: Boolean;
    EditingCodConn: Integer;
  end;

var
  frmCreateConn: TfrmCreateConn;

implementation

{$R *.lfm}

uses
  uconnstore, ucredentials, umain;

{ TfrmCreateConn }

procedure TfrmCreateConn.btnOpenLibraryClick(Sender: TObject);
begin
  OpenFile(edtLibrary);
end;

procedure TfrmCreateConn.Button2Click(Sender: TObject);
begin
  Close;
end;

procedure TfrmCreateConn.Button1Click(Sender: TObject);
var
  i: Integer;
begin
  if cbbType.ItemIndex < 0 then
  begin
    MessageDlg('ExSQL',
      'Informe o tipo de banco de dados.', mtWarning, [mbOk], 0, mbOk);
    Exit;
  end;

  for i := 0 to frmCreateConn.ControlCount - 1 do
  begin
    if frmCreateConn.Controls[i] is TGroupBox then
    begin
      if HasEmptyField(TGroupBox(frmCreateConn.Controls[i])) then
      Exit;
    end;
  end;
  SaveConn;
end;

procedure TfrmCreateConn.btnOpenDatabaseClick(Sender: TObject);
begin
  OpenFile(edtDatabase);
end;

procedure TfrmCreateConn.FormShow(Sender: TObject);
begin
  if Editing then
    cbbType.Enabled := False
  else
  begin
    cbbType.Enabled := True;
    ClearAllFields;
  end;

  cbbTypeChange(cbbType);
end;

procedure TfrmCreateConn.cbbTypeChange(Sender: TObject);
var
  SelectedCodType: Integer;
  LibraryRequired: Boolean;
begin
  SelectedCodType := 0;
  if cbbType.ItemIndex >= 0 then
    SelectedCodType := PtrInt(cbbType.Items.Objects[cbbType.ItemIndex]);

  LibraryRequired := SelectedCodType in [Ord(dbSQLite3), Ord(dbODBC)];

  if LibraryRequired then
    edtLibrary.EditLabel.Caption := 'Biblioteca*'
  else
    edtLibrary.EditLabel.Caption := 'Biblioteca';

  edtLibrary.Hint := 'Obrigatório apenas para SQLite3 e ODBC; opcional para os demais tipos de banco.';
  edtLibrary.ShowHint := True;
end;

procedure TfrmCreateConn.OpenFile(EditBox: TLabeledEdit);
begin
  if OpenDialog1.Execute then
    EditBox.Text := OpenDialog1.FileName;
end;

procedure TfrmCreateConn.FormHide(Sender: TObject);
begin
  { A senha digitada não deve permanecer na tela depois de fechada. }
  edtPassword.Clear;
end;

procedure TfrmCreateConn.SaveConn;
var
  Info: TConnectionInfo;
begin
  Info := TConnectionInfo.Create;
  try
    try
      Info.aCodConn := EditingCodConn;
      Info.aCodType := PtrInt(cbbType.Items.Objects[cbbType.ItemIndex]);
      Info.aName := edtName.Text;
      Info.aDatabase := edtDatabase.Text;
      Info.aHost := edtHost.Text;
      if Trim(edtPort.Text) <> '' then
        Info.aPort := StrToInt(edtPort.Text);
      Info.aLibrary := edtLibrary.Text;
      Info.aCharset := edtCharset.Text;
      Info.aUser := edtUser.Text;
      if Trim(edtPassword.Text) <> '' then
        Info.aPassword := ProtectSecret(edtPassword.Text);

      if Editing then
        UpdateConnection(Info)
      else
        InsertConnection(Info);
    except
      on E: Exception do
      begin
        MessageDlg('ExSQL',
          'Ocorreu um erro ao salvar a conexão "'+E.Message+'".',
          mtError, [mbOk], 0, mbOk);
        Exit;
      end;
    end;
  finally
    Info.Free;
  end;

  frmMain.LoadConnections;
  MessageDlg('ExSQL',
    StrUtils.IfThen(Editing, 'A conexão foi atualizada.', 'A conexão foi criada.'),
    mtInformation, [mbOk], 0, mbOk);
  Close;
end;

procedure TfrmCreateConn.ClearAllFields;
var
  i: Integer;
begin
  cbbType.ItemIndex := -1;
  for i := 0 to ControlCount - 1 do
    if Controls[i] is TGroupBox then
      FormClearFields(TGroupBox(Controls[i]));
end;

procedure TfrmCreateConn.FormClearFields(Container: TGroupBox);
var
  i: Integer;
begin
  for i := 0 to Container.ControlCount - 1 do
    if Container.Controls[i] is TLabeledEdit then
      TLabeledEdit(Container.Controls[i]).Clear;
end;

function TfrmCreateConn.HasEmptyField(Container: TGroupBox): Boolean;
const
  IgnoredFields: array[0..4] of string = ('edtCharset', 'edtPort', 'edtHost', 'edtUser', 'edtPassword');
var
  SelectedCodType: Integer;
  LibraryRequired: Boolean;
  i: Integer;
  TextBox: TControl;
  BoxName: String;
begin
  Result := False;

  SelectedCodType := 0;
  if cbbType.ItemIndex >= 0 then
    SelectedCodType := PtrInt(cbbType.Items.Objects[cbbType.ItemIndex]);

  { "Library" (caminho da biblioteca/driver) só faz sentido para SQLite3 (arquivo .dll do
    driver) e ODBC (driver ODBC); para os demais é irrelevante e não deve bloquear o
    salvamento da conexão. }
  LibraryRequired := SelectedCodType in [Ord(dbSQLite3), Ord(dbODBC)];

  for i := 0 to Container.ControlCount - 1 do
  begin
    if Container.Controls[i] is TLabeledEdit then
    begin
      TextBox := Container.Controls[i];
      BoxName := TLabeledEdit(TextBox).Name;

      if StrUtils.MatchText(BoxName, IgnoredFields) then
        Continue;

      if (BoxName = 'edtLibrary') and (not LibraryRequired) then
        Continue;

      if (Trim(TLabeledEdit(TextBox).Text) = '') then
      begin
        MessageDlg('ExSQL',
          'Informe o "' + TLabeledEdit(TextBox).EditLabel.Caption + '" na caixa.',
          mtWarning, [mbOk], 0, mbOk);
        TLabeledEdit(TextBox).SetFocus;
        Result := True;
        Exit;
      end;
    end;
  end;
end;

end.

