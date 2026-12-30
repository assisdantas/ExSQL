unit umessages;

{$mode ObjFPC}{$H+}

{ Mensagens e perguntas ao usuário, com a mesma aparência em qualquer tela. }

interface

uses
  Forms, Controls;

procedure ShowInfo(const aText: String);
procedure ShowWarning(const aText: String);
procedure ShowError(const aText: String);
{ aAction é o texto do botão que confirma. O foco fica no outro. }
function Confirm(const aText: String; const aAction: String = 'Sim'): Boolean;
{ Para quando recusar causa perda: só o botão aRefuse recusa. }
function ConfirmSafe(const aText, aAction, aRefuse: String): Boolean;
{ Pede um texto. False se cancelado. }
function AskText(const aPrompt: String; var aValue: String): Boolean;
{ mrYes para salvar, mrNo para descartar e mrCancel para voltar. }
function AskToSave(const aText: String): TModalResult;

implementation

uses
  Classes, SysUtils, Math, StdCtrls, Buttons, ExtCtrls, Clipbrd, LCLType, LCLIntf, uicons;

const
  MAX_TEXT = 1500;

type
  TMessageForm = class(TForm)
  private
    FLeft, FTextBottom: Integer;
    FCopyText: String;
    procedure CopyClick(Sender: TObject);
  public
    function AddButton(const aCaption, aIcon: String; aResult: TModalResult): TBitBtn;
  end;

{ Da direita para a esquerda. }
function TMessageForm.AddButton(const aCaption, aIcon: String; aResult: TModalResult): TBitBtn;
begin
  Result := TBitBtn.Create(Self);
  Result.Parent := Self;
  Result.Caption := aCaption;
  Result.Font := Font;
  Result.Width := Canvas.TextWidth(aCaption) + Scale96ToForm(48);
  if Result.Width < Scale96ToForm(88) then Result.Width := Scale96ToForm(88);
  Result.Height := Scale96ToForm(28);
  SetButtonIcon(Result, aIcon);
  Dec(FLeft, Result.Width + Scale96ToForm(8));
  Result.Left := FLeft;
  Result.Top := ClientHeight - Result.Height - Scale96ToForm(12);
  Result.ModalResult := aResult;
  Result.Default := False;
end;

procedure TMessageForm.CopyClick(Sender: TObject);
begin
  Clipboard.AsText := FCopyText;
end;

function CreateForm(const aText, aIcon: String): TMessageForm;
var
  Content: TLabel;
  Picture: TImage;
  Shown: String;
  Area: TRect;
begin
  Result := TMessageForm.CreateNew(nil);
  Result.Caption := 'ExSQL';
  Result.BorderStyle := bsDialog;
  Result.Position := poMainFormCenter;
  if not Assigned(Application.MainForm) or not Application.MainForm.Visible then Result.Position := poScreenCenter;
  Result.FCopyText := aText;

  Picture := TImage.Create(Result);
  Picture.Parent := Result;
  Picture.Images := Icons;
  Picture.ImageIndex := IconIndex(aIcon);
  Picture.ImageWidth := 32;
  Picture.SetBounds(Result.Scale96ToForm(16), Result.Scale96ToForm(16), Result.Scale96ToForm(32), Result.Scale96ToForm(32));

  Content := TLabel.Create(Result);
  Content.Parent := Result;
  Content.ShowAccelChar := False;
  Content.WordWrap := True;
  Content.AutoSize := False;
  Shown := aText;
  if Length(aText) > MAX_TEXT then
    Shown := UTF8Encode(Copy(UTF8Decode(aText), 1, MAX_TEXT)) + '...';
  Content.Caption := Shown;
  Area := Rect(0, 0, Result.Scale96ToForm(440), 0);
  Result.Canvas.Font := Result.Font;
  DrawText(Result.Canvas.Handle, PChar(Shown), Length(Shown), Area, DT_CALCRECT or DT_WORDBREAK or DT_NOPREFIX);
  Content.SetBounds(Result.Scale96ToForm(64), Result.Scale96ToForm(20),
    EnsureRange(Area.Right + 4, Result.Scale96ToForm(280), Result.Scale96ToForm(640)), Area.Bottom + 4);

  Result.FTextBottom := Content.Top + Content.Height;
  Result.ClientWidth := Content.Left + Content.Width + Result.Scale96ToForm(24);
  Result.ClientHeight := Content.Top + Content.Height + Result.Scale96ToForm(64);
  if Result.ClientHeight < Result.Scale96ToForm(116) then Result.ClientHeight := Result.Scale96ToForm(116);
  Result.FLeft := Result.ClientWidth - Result.Scale96ToForm(8);
end;

procedure ShowMessageForm(const aText, aIcon: String; aCanCopy: Boolean);
var
  Form: TMessageForm;
  Button: TBitBtn;
begin
  Form := CreateForm(aText, aIcon);
  try
    Button := Form.AddButton('OK', 'ok', mrOK);
    Button.Default := True;
    Button.Cancel := True;
    Form.ActiveControl := Button;
    if aCanCopy then
      Form.AddButton('Copiar', 'copy', mrNone).OnClick := @Form.CopyClick;
    Form.ShowModal;
  finally
    Form.Free;
  end;
end;

procedure ShowInfo(const aText: String);
begin
  ShowMessageForm(aText, 'about', False);
end;

procedure ShowWarning(const aText: String);
begin
  ShowMessageForm(aText, 'attention', False);
end;

procedure ShowError(const aText: String);
begin
  ShowMessageForm(aText, 'warning', True);
end;

function Confirm(const aText: String; const aAction: String): Boolean;
var
  Form: TMessageForm;
  Button: TBitBtn;
begin
  Form := CreateForm(aText, 'question');
  try
    if aAction = 'Sim' then
      Button := Form.AddButton('Não', 'cancel-dialog', mrNo)
    else
      Button := Form.AddButton('Cancelar', 'cancel-dialog', mrNo);
    Button.Cancel := True;
    Form.ActiveControl := Button;
    Form.AddButton(aAction, 'ok', mrYes);
    Result := Form.ShowModal = mrYes;
  finally
    Form.Free;
  end;
end;

function ConfirmSafe(const aText, aAction, aRefuse: String): Boolean;
var
  Form: TMessageForm;
  Button: TBitBtn;
begin
  Form := CreateForm(aText, 'question');
  try
    Form.AddButton(aRefuse, 'trash', mrNo);
    Button := Form.AddButton(aAction, 'ok', mrYes);
    Button.Default := True;
    Button.Cancel := True;
    Form.ActiveControl := Button;
    Result := Form.ShowModal <> mrNo;
  finally
    Form.Free;
  end;
end;

function AskText(const aPrompt: String; var aValue: String): Boolean;
var
  Form: TMessageForm;
  Button: TBitBtn;
  Edit: TEdit;
begin
  Form := CreateForm(aPrompt, 'question');
  try
    if Form.ClientWidth < Form.Scale96ToForm(440) then Form.ClientWidth := Form.Scale96ToForm(440);
    Form.FLeft := Form.ClientWidth - Form.Scale96ToForm(8);
    Edit := TEdit.Create(Form);
    Edit.Parent := Form;
    Edit.SetBounds(Form.Scale96ToForm(64), Form.FTextBottom + Form.Scale96ToForm(6),
      Form.ClientWidth - Form.Scale96ToForm(80), Form.Scale96ToForm(23));
    Edit.Text := aValue;
    Form.ClientHeight := Edit.Top + Edit.Height + Form.Scale96ToForm(56);
    Button := Form.AddButton('Cancelar', 'cancel-dialog', mrCancel);
    Button.Cancel := True;
    Button := Form.AddButton('OK', 'ok', mrOK);
    Button.Default := True;
    Form.ActiveControl := Edit;
    Edit.SelectAll;
    Result := Form.ShowModal = mrOK;
    if Result then aValue := Edit.Text;
  finally
    Form.Free;
  end;
end;

function AskToSave(const aText: String): TModalResult;
var
  Form: TMessageForm;
  Button: TBitBtn;
begin
  Form := CreateForm(aText, 'question');
  try
    Form.AddButton('Cancelar', 'cancel-dialog', mrCancel).Cancel := True;
    Form.AddButton('Não salvar', 'trash', mrNo);
    Button := Form.AddButton('Salvar', 'save', mrYes);
    Button.Default := True;
    Form.ActiveControl := Button;
    Result := Form.ShowModal;
    if not (Result in [mrYes, mrNo]) then Result := mrCancel;
  finally
    Form.Free;
  end;
end;

end.
