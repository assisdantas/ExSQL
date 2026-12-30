unit uabout;

{$mode ObjFPC}{$H+}

interface

uses
  Classes, SysUtils, Forms, Controls, Graphics, Dialogs, StdCtrls, ExtCtrls,
  Buttons;

type

  { TfrmAbout }

  TfrmAbout = class(TForm)
    btnOK: TBitBtn;
    imgLogo: TImage;
    lblTitle: TLabel;
    lblDescription: TLabel;
    lblVersion: TLabel;
    lblAuthor: TLabel;
    lblLicense: TLabel;
    procedure FormCreate(Sender: TObject);
  end;

var
  frmAbout: TfrmAbout;

implementation

{$R *.lfm}

uses
  uicons, uversion;

procedure TfrmAbout.FormCreate(Sender: TObject);
begin
  LoadLogo(imgLogo);
  SetButtonIcon(btnOK, 'ok');
  lblVersion.Caption := 'Versão ' + AppVersion;
  lblVersion.Visible := AppVersion <> '';
end;

end.
