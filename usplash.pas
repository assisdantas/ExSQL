unit usplash;

{$mode ObjFPC}{$H+}

interface

uses
  Classes, SysUtils, Forms, Controls, Graphics, Dialogs, StdCtrls, ExtCtrls;

type

  { TfrmSplash }

  TfrmSplash = class(TForm)
    imgLogo: TImage;
    lblTitle: TLabel;
    lblDescription: TLabel;
    procedure FormCreate(Sender: TObject);
  end;

var
  frmSplash: TfrmSplash;

implementation

{$R *.lfm}

uses
  uicons;

procedure TfrmSplash.FormCreate(Sender: TObject);
begin
  LoadLogo(imgLogo);
end;

end.

