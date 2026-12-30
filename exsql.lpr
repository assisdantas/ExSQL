program ExSQL;

{$mode objfpc}{$H+}

uses
  {$IFDEF UNIX}
  cthreads,
  {$ENDIF}
  {$IFDEF HASAMIGA}
  athreads,
  {$ENDIF}
  Interfaces, SysUtils, Dialogs, Classes, // this includes the LCL widgetset
  Forms, umain, ucreateconn, utils, usplash, uconnfactory, uabout, uhistory, ulog, upaths, usettings, utheme
  { you can add units after this };

{$R *.res}

var
  SplashScreen: TfrmSplash;
  Settings: TSettings;

begin
  SplashScreen := nil;
  try
  RequireDerivedFormResource := True;
  Application.Scaled := True;
  {$PUSH}{$WARN 5044 OFF}
  Application.MainFormOnTaskbar := True;
  {$POP}
  { Antes de qualquer janela. }
  Settings := TSettings.Create;
  try
    Settings.Load(SettingsFile);
    InitTheme(Settings.Theme);
  finally
    Settings.Free;
  end;
  Application.Initialize;
  Application.OnException := @AppExceptionHandler.Handle;

  SplashScreen := TfrmSplash.Create(Application);
  SplashScreen.Show;

  { Criar formulários }
  Application.CreateForm(TfrmMain, frmMain);
  Application.CreateForm(TfrmCreateConn, frmCreateConn);
  //Application.CreateForm(TfrmSplash, frmSplash);

  { Executar funções e procedimentos básicos }
  CreateMainConnection;
  frmMain.LoadConnections;
  frmMain.PurgeOldHistory;
  LoadDatabaseTypes(frmCreateConn.cbbType);

  SplashScreen.Refresh;
  SplashScreen.Hide;
  FreeAndNil(SplashScreen);

  frmMain.RecoverDocuments;
  Application.Run;
  except
    on E: Exception do
    begin
      LogError('Falha ao iniciar: ' + E.Message);
      if Assigned(SplashScreen) then
        SplashScreen.Hide;
      MessageDlg('ExSQL',
        'Ocorreu um erro inesperado ao iniciar a aplicação: "'+E.Message+'".',
        mtError, [mbOk], 0, mbOk);
    end;
  end;
end.

