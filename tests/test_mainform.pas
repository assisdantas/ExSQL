unit test_mainform;

{$mode objfpc}{$H+}

{ Fluxo pela tela principal, com um banco SQLite temporário. }

interface

uses
  Classes, fpcunit, testregistry, ExtCtrls, ComCtrls, PairSplitter;

type
  TMainFormTest = class(TTestCase)
  private
    FDir: String;
    FDialogs: Integer;
    FDialogTimer: TTimer;
    procedure AnswerNo(Sender: TObject);
    procedure Execute(const aSQL: String);
    function Tab: TTabSheet;
  protected
    procedure SetUp; override;
    procedure TearDown; override;
  published
    procedure PreservaOrdenaEAvisaAoFechar;
    procedure FormularioNaoGuardaSenha;
  end;

implementation

uses
  SysUtils, Forms, Controls, SynEdit, DBGrids, SQLDB, SQLite3Conn,
  umain, ucreateconn, uconnfactory, uconnstore, uinternaldb, uqueryexec, upaths;

procedure TMainFormTest.SetUp;
var
  Info: TConnectionInfo;
begin
  FDir := IncludeTrailingPathDelimiter(DataDir);
  AssertTrue('os testes exigem ' + DATA_DIR_VARIABLE, GetEnvironmentVariable(DATA_DIR_VARIABLE) <> '');
  DeleteFile(FDir + 'usuario.db');
  DeleteFile(InternalDatabaseFile);
  PrepareInternalDatabase(InternalDatabaseFile, '');
  OpenInternalDatabase(InternalDatabaseFile);
  Info := TConnectionInfo.Create;
  try
    Info.aName := 'Teste';
    Info.aCodType := 6;
    Info.aDatabase := FDir + 'usuario.db';
    InsertConnection(Info);
  finally
    Info.Free;
  end;
  frmMain := TfrmMain.Create(nil);
  frmCreateConn := TfrmCreateConn.Create(nil);
  frmMain.LoadConnections;
  FDialogTimer := TTimer.Create(nil);
  FDialogTimer.Interval := 200;
  FDialogTimer.OnTimer := @AnswerNo;
  FDialogs := 0;
end;

procedure TMainFormTest.TearDown;
begin
  FDialogTimer.Free;
  FreeAndNil(frmCreateConn);
  FreeAndNil(frmMain);
  CloseInternalDatabase;
end;

{ Responde "Não" à caixa de diálogo aberta. O executável de testes não tem o
  manifesto do Windows, então a LCL usa um formulário próprio para o diálogo. }
procedure TMainFormTest.AnswerNo(Sender: TObject);
begin
  if Assigned(Screen.ActiveCustomForm) and (fsModal in Screen.ActiveCustomForm.FormState) then
  begin
    Inc(FDialogs);
    Screen.ActiveCustomForm.ModalResult := mrNo;
  end;
end;

function TMainFormTest.Tab: TTabSheet;
begin
  Result := frmMain.PageControl1.ActivePage;
end;

procedure TMainFormTest.Execute(const aSQL: String);
var
  Limit: QWord;
begin
  (Tab.FindComponent('TabSQLEditor') as TSynEdit).Text := aSQL;
  frmMain.actExecuteSQLExecute(nil);
  Limit := GetTickCount64 + 5000;
  while frmMain.actCancelExecution.Enabled and (GetTickCount64 < Limit) do
  begin
    Application.ProcessMessages;
    CheckSynchronize(10);
  end;
  AssertFalse('execução não terminou', frmMain.actCancelExecution.Enabled);
end;

procedure TMainFormTest.PreservaOrdenaEAvisaAoFechar;
var
  Query: TSQLQuery;
  Grid: TDBGrid;
begin
  frmMain.tvwConnection.Selected := frmMain.tvwConnection.Items[0];
  frmMain.actConnectExecute(nil);
  frmMain.actEditSQLExecute(nil);
  Query := Tab.FindComponent('TabQuery') as TSQLQuery;
  Grid := Tab.FindComponent('TabGrid') as TDBGrid;

  Execute('create table a (x integer)');
  AssertTrue('Commit deve ficar disponível', frmMain.actCommit.Enabled);
  Execute('insert into a values (1)');
  Execute('insert into a values (2)');
  Execute('insert into a values (3)');
  Execute('select x from a order by x limit 2');
  AssertEquals('dados pendentes preservados', 1, Query.Fields[0].AsInteger);

  frmMain.DBGrid1TitleClick(Grid.Columns[0]);
  AssertEquals('ordenação alternada', 3, Query.Fields[0].AsInteger);
  Query.Last;
  AssertEquals('LIMIT preservado', 2, Query.RecordCount);

  AssertFalse('fechar com pendências deve perguntar', frmMain.CloseQuery);
  AssertTrue('o aviso deve aparecer', FDialogs > 0);

  (Tab.FindComponent('TabTransac') as TTabTransaction).Commit;
  FDialogs := 0;
  Execute('select count(*) from a');
  AssertEquals(3, Query.Fields[0].AsInteger);
  AssertFalse('leitura não habilita Commit', frmMain.actCommit.Enabled);
  AssertTrue('sem pendências fecha direto', frmMain.CloseQuery);
  AssertEquals(0, FDialogs);

  frmMain.actDisconnectExecute(nil);
  AssertTrue('a aba perde a conexão', Query.DataBase = nil);
end;

procedure TMainFormTest.FormularioNaoGuardaSenha;
begin
  frmCreateConn.edtPassword.Text := 'segredo';
  frmCreateConn.edtName.Text := 'antigo';
  frmCreateConn.FormHide(nil);
  AssertEquals('', frmCreateConn.edtPassword.Text);
  frmCreateConn.Editing := False;
  frmCreateConn.FormShow(nil);
  AssertEquals('', frmCreateConn.edtName.Text);
end;

initialization
  RegisterClass(TPairSplitterSide);
  RegisterTest(TMainFormTest);

end.
