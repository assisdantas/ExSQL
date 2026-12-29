unit ucreateconn;

{$mode ObjFPC}{$H+}

interface

uses
  Classes, SysUtils, Forms, Controls, Graphics, Dialogs, ExtCtrls,
  StdCtrls, Buttons, udbtypes;

type

  { TfrmCreateConn }

  TfrmCreateConn = class(TForm)
    Button1: TButton;
    Button2: TButton;
    btnTest: TButton;
    cbbType: TComboBox;
    cbbGroup: TComboBox;
    chkFavorite: TCheckBox;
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
    lblGroup: TLabel;
    OpenDialog1: TOpenDialog;
    btnOpenLibrary: TSpeedButton;
    btnOpenDatabase: TSpeedButton;
    procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure btnTestClick(Sender: TObject);
    procedure btnOpenLibraryClick(Sender: TObject);
    procedure btnOpenDatabaseClick(Sender: TObject);
    procedure cbbTypeChange(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormHide(Sender: TObject);
    procedure FormShow(Sender: TObject);
  private
    { Dados gravados da conexão em edição; nil ao criar. }
    FEditing: TConnectionInfo;
    { Teste em andamento cujo resultado ainda interessa. }
    FTest: TObject;
    procedure OpenFile(EditBox: TLabeledEdit);
    procedure FillFields(aInfo: TConnectionInfo);
    function SelectedType: TDBType;
    function CheckRequired: Boolean;
    function BuildInfo: TConnectionInfo;
    procedure TestFinished(Sender: TObject);
  public
    { Abre para criar (aInfo = nil) ou editar. Devolve True se gravou. }
    function EditConnection(aInfo: TConnectionInfo; aGroups: TStrings): Boolean;
  end;

var
  frmCreateConn: TfrmCreateConn;

implementation

{$R *.lfm}

uses
  uconnstore, ucredentials, udbsession;

{ TfrmCreateConn }

function TfrmCreateConn.EditConnection(aInfo: TConnectionInfo; aGroups: TStrings): Boolean;
begin
  FEditing := aInfo;
  try
    cbbGroup.Items.Assign(aGroups);
    Result := ShowModal = mrOK;
  finally
    FEditing := nil;
  end;
end;

procedure TfrmCreateConn.FormCreate(Sender: TObject);
begin
  edtLibrary.ShowHint := True;
  edtDatabase.ShowHint := True;
end;

procedure TfrmCreateConn.FormShow(Sender: TObject);
begin
  FillFields(FEditing);
  cbbType.Enabled := not Assigned(FEditing);
  if Assigned(FEditing) then
    Caption := 'Editar conexão'
  else
    Caption := 'Criar conexão';
  cbbTypeChange(cbbType);
end;

procedure TfrmCreateConn.FormHide(Sender: TObject);
begin
  { A senha digitada não deve permanecer na tela depois de fechada. }
  edtPassword.Clear;
  FTest := nil;
  btnTest.Enabled := True;
  btnTest.Caption := '&Testar conexão';
end;

procedure TfrmCreateConn.FillFields(aInfo: TConnectionInfo);
var
  Empty: TConnectionInfo;
  i: Integer;
begin
  Empty := nil;
  if not Assigned(aInfo) then
  begin
    Empty := TConnectionInfo.Create;
    aInfo := Empty;
  end;
  try
    cbbType.ItemIndex := -1;
    for i := 0 to cbbType.Items.Count - 1 do
      if PtrInt(cbbType.Items.Objects[i]) = aInfo.aCodType then
        cbbType.ItemIndex := i;
    edtLibrary.Text := aInfo.aLibrary;
    edtCharset.Text := aInfo.aCharset;
    edtName.Text := aInfo.aName;
    edtHost.Text := aInfo.aHost;
    edtPort.Text := '';
    if aInfo.aPort > 0 then
      edtPort.Text := IntToStr(aInfo.aPort);
    edtDatabase.Text := aInfo.aDatabase;
    cbbGroup.Text := aInfo.aGroup;
    chkFavorite.Checked := aInfo.aFavorite;
    edtUser.Text := aInfo.aUser;
    edtPassword.Text := '';
    { Sem informar, a senha gravada é mantida. }
    if aInfo.aPassword <> '' then
      edtPassword.TextHint := '(manter a senha atual)'
    else
      edtPassword.TextHint := '';
  finally
    Empty.Free;
  end;
end;

function TfrmCreateConn.SelectedType: TDBType;
begin
  Result := dbUnknown;
  if cbbType.ItemIndex >= 0 then
    Result := TDBType(PtrInt(cbbType.Items.Objects[cbbType.ItemIndex]));
end;

procedure TfrmCreateConn.cbbTypeChange(Sender: TObject);
var
  Kind: TDBType;
  IsServer: Boolean;
begin
  Kind := SelectedType;
  IsServer := not (Kind in [dbSQLite3, dbODBC]);
  edtLibrary.Enabled := (Kind = dbUnknown) or (Kind in DB_WITH_CLIENT_LIBRARY);
  btnOpenLibrary.Enabled := edtLibrary.Enabled;
  edtHost.Enabled := IsServer;
  edtPort.Enabled := IsServer;
  edtCharset.Enabled := not (Kind in [dbOracle, dbODBC]);
  edtUser.Enabled := Kind <> dbSQLite3;
  edtPassword.Enabled := Kind <> dbSQLite3;

  case Kind of
    dbSQLite3: edtLibrary.Hint := 'O SQLite usa a biblioteca que acompanha o ExSQL.';
    dbODBC: edtLibrary.Hint := 'O ODBC usa o gerenciador de drivers do sistema.';
    else
      edtLibrary.Hint := Format('Opcional. Biblioteca cliente de %d bits; vazio usa a encontrada no PATH.',
        [SizeOf(Pointer) * 8]);
  end;
  if Kind = dbODBC then
    edtDatabase.Hint := 'Nome do DSN ou "Driver={...};chave=valor".'
  else
    edtDatabase.Hint := '';
end;

procedure TfrmCreateConn.btnOpenLibraryClick(Sender: TObject);
begin
  OpenFile(edtLibrary);
end;

procedure TfrmCreateConn.btnOpenDatabaseClick(Sender: TObject);
begin
  OpenFile(edtDatabase);
end;

procedure TfrmCreateConn.OpenFile(EditBox: TLabeledEdit);
begin
  if OpenDialog1.Execute then
    EditBox.Text := OpenDialog1.FileName;
end;

function TfrmCreateConn.CheckRequired: Boolean;

  function Filled(aEdit: TLabeledEdit): Boolean;
  begin
    Result := Trim(aEdit.Text) <> '';
    if Result then Exit;
    MessageDlg('ExSQL', 'Informe o campo "' + aEdit.EditLabel.Caption + '".', mtWarning, [mbOk], 0, mbOk);
    if aEdit.CanFocus then aEdit.SetFocus;
  end;

begin
  Result := SelectedType <> dbUnknown;
  if not Result then
  begin
    MessageDlg('ExSQL', 'Informe o tipo de banco de dados.', mtWarning, [mbOk], 0, mbOk);
    Exit;
  end;
  Result := Filled(edtName) and Filled(edtDatabase);
end;

function TfrmCreateConn.BuildInfo: TConnectionInfo;
begin
  Result := TConnectionInfo.Create;
  try
    if Assigned(FEditing) then
      Result.aCodConn := FEditing.aCodConn;
    Result.aCodType := Ord(SelectedType);
    Result.aName := Trim(edtName.Text);
    Result.aDatabase := Trim(edtDatabase.Text);
    Result.aHost := Trim(edtHost.Text);
    Result.aPort := StrToIntDef(Trim(edtPort.Text), 0);
    if edtLibrary.Enabled then
      Result.aLibrary := Trim(edtLibrary.Text);
    Result.aCharset := Trim(edtCharset.Text);
    Result.aUser := edtUser.Text;
    Result.aGroup := Trim(cbbGroup.Text);
    Result.aFavorite := chkFavorite.Checked;
    if edtPassword.Text <> '' then
      Result.aPassword := ProtectSecret(edtPassword.Text);
  except
    Result.Free;
    raise;
  end;
end;

procedure TfrmCreateConn.btnTestClick(Sender: TObject);
var
  Info: TConnectionInfo;
  Test: TConnectionTestThread;
begin
  if not CheckRequired then Exit;
  Info := BuildInfo;
  try
    if (Info.aPassword = '') and Assigned(FEditing) then
      Info.aPassword := FEditing.aPassword;
    Test := TConnectionTestThread.Create(Info, @TestFinished);
  finally
    Info.Free;
  end;
  FTest := Test;
  btnTest.Enabled := False;
  btnTest.Caption := 'Testando...';
  Test.Start;
end;

procedure TfrmCreateConn.TestFinished(Sender: TObject);
var
  Test: TConnectionTestThread;
begin
  { A tela foi fechada antes da resposta. }
  if Sender <> FTest then Exit;
  Test := TConnectionTestThread(Sender);
  FTest := nil;
  btnTest.Enabled := True;
  btnTest.Caption := '&Testar conexão';
  if Test.ErrorMessage <> '' then
    MessageDlg('ExSQL', 'Não foi possível conectar.' + LineEnding + LineEnding + Test.ErrorMessage,
      mtError, [mbOk], 0, mbOk)
  else if Test.ServerVersion <> '' then
    MessageDlg('ExSQL', 'Conexão realizada. Versão do servidor: ' + Test.ServerVersion, mtInformation, [mbOk], 0, mbOk)
  else
    MessageDlg('ExSQL', 'Conexão realizada.', mtInformation, [mbOk], 0, mbOk);
end;

procedure TfrmCreateConn.Button1Click(Sender: TObject);
var
  Info: TConnectionInfo;
begin
  if not CheckRequired then Exit;
  try
    Info := BuildInfo;
    try
      if Assigned(FEditing) then
        UpdateConnection(Info)
      else
        InsertConnection(Info);
    finally
      Info.Free;
    end;
    ModalResult := mrOK;
  except
    on E: Exception do
      MessageDlg('ExSQL', 'Ocorreu um erro ao salvar a conexão "' + E.Message + '".', mtError, [mbOk], 0, mbOk);
  end;
end;

procedure TfrmCreateConn.Button2Click(Sender: TObject);
begin
  ModalResult := mrCancel;
end;

end.
