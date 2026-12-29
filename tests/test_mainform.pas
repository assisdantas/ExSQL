unit test_mainform;

{$mode objfpc}{$H+}

{ Fluxo pela tela principal, com um banco SQLite temporário. }

interface

uses
  Classes, fpcunit, testregistry, ExtCtrls, PairSplitter, Controls, udbtypes, ueditortab;

type
  TMainFormTest = class(TTestCase)
  private
    FDir: String;
    FDialogs: Integer;
    FAnswer: Integer;
    FDialogTimer: TTimer;
    procedure AnswerDialog(Sender: TObject);
    procedure AddConnection(const aName, aGroup: String; aFavorite: Boolean);
    procedure SelectConnection(const aName: String);
    procedure Pump(aMilliseconds: Integer);
    procedure WaitIdle(aTab: TEditorTab);
    procedure Execute(const aSQL: String);
    function OpenTab: TEditorTab;
    function Tab: TEditorTab;
    function FirstValue: Integer;
  protected
    procedure SetUp; override;
    procedure TearDown; override;
  published
    procedure PreservaOrdenaEAvisaAoFechar;
    procedure ScriptComVariosResultados;
    procedure ErroMostraLinhaEPreservaPendencias;
    procedure LimitaECarregaTodas;
    procedure AbasExecutamAoMesmoTempo;
    procedure CancelaExecucao;
    procedure AbandonaExecucao;
    procedure Autocommit;
    procedure ArvoreComGruposEFavoritas;
    procedure RecarregarMantemConexaoAberta;
    procedure ReconectaAbaSuspensa;
    procedure FalhaDeConexaoAvisa;
    procedure SalvaEAbreDocumento;
    procedure FecharAbaComTextoPergunta;
    procedure ComentaFormataELocaliza;
    procedure CompletaColunasDoApelido;
    procedure RecuperaDocumento;
    procedure FormularioNaoGuardaSenha;
    procedure FormularioTestaConexao;
    procedure PreferenciasRecusamAtalhoRepetido;
  end;

implementation

uses
  SysUtils, Forms, Dialogs, ComCtrls, umain, ucreateconn, uconnstore, uinternaldb, utils, upaths, urecovery,
  usettings, upreferences, utextfile;

const
  LONG_QUERY = 'with recursive t(n) as (select 1 union all select n + 1 from t where n < %d) select count(*) from t';

procedure TMainFormTest.AddConnection(const aName, aGroup: String; aFavorite: Boolean);
var
  Info: TConnectionInfo;
begin
  Info := TConnectionInfo.Create;
  try
    Info.aName := aName;
    Info.aGroup := aGroup;
    Info.aFavorite := aFavorite;
    Info.aCodType := Ord(dbSQLite3);
    Info.aDatabase := FDir + 'usuario.db';
    InsertConnection(Info);
  finally
    Info.Free;
  end;
end;

procedure TMainFormTest.SetUp;
begin
  FDir := IncludeTrailingPathDelimiter(DataDir);
  AssertTrue('os testes exigem ' + DATA_DIR_VARIABLE, GetEnvironmentVariable(DATA_DIR_VARIABLE) <> '');
  DeleteFile(FDir + 'usuario.db');
  DeleteFile(FDir + 'documento.sql');
  DeleteFile(SettingsFile);
  DeleteFile(InternalDatabaseFile);
  PrepareInternalDatabase(InternalDatabaseFile, '');
  OpenInternalDatabase(InternalDatabaseFile);
  AddConnection('Teste', '', False);
  frmMain := TfrmMain.Create(nil);
  frmCreateConn := TfrmCreateConn.Create(nil);
  LoadDatabaseTypes(frmCreateConn.cbbType);
  frmMain.LoadConnections;
  FAnswer := mrNo;
  FDialogTimer := TTimer.Create(nil);
  FDialogTimer.Interval := 100;
  FDialogTimer.OnTimer := @AnswerDialog;
  FDialogs := 0;
end;

procedure TMainFormTest.TearDown;
begin
  FDialogTimer.Free;
  FreeAndNil(frmCreateConn);
  FreeAndNil(frmMain);
  CloseInternalDatabase;
end;

{ Responde à caixa de diálogo aberta. O executável de testes não tem o manifesto
  do Windows, então a LCL usa um formulário próprio para o diálogo. }
procedure TMainFormTest.AnswerDialog(Sender: TObject);
begin
  if Assigned(Screen.ActiveCustomForm) and (fsModal in Screen.ActiveCustomForm.FormState) then
  begin
    Inc(FDialogs);
    Screen.ActiveCustomForm.ModalResult := FAnswer;
  end;
end;

procedure TMainFormTest.Pump(aMilliseconds: Integer);
var
  Limit: QWord;
begin
  Limit := GetTickCount64 + QWord(aMilliseconds);
  repeat
    Application.ProcessMessages;
    CheckSynchronize(10);
  until GetTickCount64 >= Limit;
end;

procedure TMainFormTest.WaitIdle(aTab: TEditorTab);
var
  Limit: QWord;
begin
  Limit := GetTickCount64 + 10000;
  while aTab.Running and (GetTickCount64 < Limit) do
    Pump(10);
  AssertFalse('execução não terminou', aTab.Running);
end;

procedure TMainFormTest.SelectConnection(const aName: String);
var
  i: Integer;
begin
  for i := 0 to frmMain.tvwConnection.Items.Count - 1 do
    if Assigned(frmMain.tvwConnection.Items[i].Data) and
       (TConnectionInfo(frmMain.tvwConnection.Items[i].Data).aName = aName) then
    begin
      frmMain.tvwConnection.Selected := frmMain.tvwConnection.Items[i];
      Exit;
    end;
  Fail('conexão não encontrada: ' + aName);
end;

function TMainFormTest.OpenTab: TEditorTab;
begin
  SelectConnection('Teste');
  frmMain.actEditSQLExecute(nil);
  Result := Tab;
end;

function TMainFormTest.Tab: TEditorTab;
begin
  Result := frmMain.PageControl1.ActivePage as TEditorTab;
end;

procedure TMainFormTest.Execute(const aSQL: String);
begin
  Tab.Editor.Text := aSQL;
  frmMain.actExecuteSQLExecute(nil);
  WaitIdle(Tab);
end;

function TMainFormTest.FirstValue: Integer;
begin
  AssertNotNull('sem resultado: ' + Tab.Messages.Text, Tab.ActiveResult);
  Result := Tab.ActiveResult.Data.Fields[0].AsInteger;
end;

procedure TMainFormTest.PreservaOrdenaEAvisaAoFechar;
begin
  OpenTab;
  Execute('create table a (x integer)');
  AssertTrue('Commit deve ficar disponível', frmMain.actCommit.Enabled);
  Execute('insert into a values (1)');
  Execute('insert into a values (2)');
  Execute('insert into a values (3)');
  Execute('select x from a order by x limit 2');
  AssertEquals('dados pendentes preservados', 1, FirstValue);

  Tab.ActiveResult.Grid.OnTitleClick(Tab.ActiveResult.Grid.Columns[0]);
  WaitIdle(Tab);
  AssertEquals('ordenação alternada', 3, FirstValue);
  AssertEquals('LIMIT preservado', 2, Tab.ActiveResult.Data.RecordCount);

  AssertFalse('fechar com pendências deve perguntar', frmMain.CloseQuery);
  AssertTrue('o aviso deve aparecer', FDialogs > 0);

  FAnswer := mrYes;
  frmMain.actCommitExecute(nil);
  AssertFalse(frmMain.actCommit.Enabled);
  AssertEquals('o resultado sobrevive ao commit', 3, FirstValue);
  Execute('select count(*) from a');
  AssertEquals(3, FirstValue);
  AssertFalse('leitura não habilita Commit', frmMain.actCommit.Enabled);

  Tab.Editor.Modified := False;
  FDialogs := 0;
  AssertTrue('sem pendências fecha direto', frmMain.CloseQuery);
  AssertEquals(0, FDialogs);
end;

procedure TMainFormTest.ScriptComVariosResultados;
begin
  OpenTab;
  Execute('select 1 as um;' + LineEnding + 'create table b (x integer);' + LineEnding +
    'insert into b values (5);' + LineEnding + 'select x from b;');
  AssertEquals(Tab.Messages.Text, 2, Tab.Results.PageCount);
  AssertTrue(Tab.Results.ShowTabs);
  AssertEquals(1, FirstValue);
  Tab.Results.ActivePageIndex := 1;
  AssertEquals(5, FirstValue);
  AssertTrue('mensagens por instrução', Pos('Instrução 4 (linha 4)', Tab.Messages.Text) > 0);

  { Só a instrução no cursor. }
  Tab.Editor.CaretXY := Point(3, 1);
  frmMain.actExecuteCurrentExecute(nil);
  WaitIdle(Tab);
  AssertEquals(1, Tab.Results.PageCount);
  AssertEquals(1, FirstValue);
end;

procedure TMainFormTest.ErroMostraLinhaEPreservaPendencias;
begin
  OpenTab;
  Execute('create table c (x integer);' + LineEnding + LineEnding + 'select * from nao_existe;' + LineEnding +
    'select 1;');
  AssertEquals(3, Tab.ErrorLine);
  AssertEquals('para no primeiro erro', 0, Tab.Results.PageCount);
  AssertTrue('o que já rodou continua pendente', Tab.HasPendingWork);
  AssertTrue(Pos('Erro', Tab.Messages.Text) > 0);
end;

procedure TMainFormTest.LimitaECarregaTodas;
begin
  frmMain.Settings.MaxRows := 10;
  OpenTab;
  Execute('with recursive t(n) as (select 1 union all select n + 1 from t where n < 25) select n from t');
  AssertTrue(Tab.ActiveResult.Truncated);
  AssertEquals(10, Tab.ActiveResult.Data.RecordCount);
  Tab.Reload(Tab.ActiveResult, Tab.ActiveResult.CurrentSQL, 0);
  WaitIdle(Tab);
  AssertFalse(Tab.ActiveResult.Truncated);
  AssertEquals(25, Tab.ActiveResult.Data.RecordCount);
end;

procedure TMainFormTest.AbasExecutamAoMesmoTempo;
var
  Slow, Fast: TEditorTab;
begin
  Slow := OpenTab;
  Slow.Editor.Text := Format(LONG_QUERY, [2000000000]);
  frmMain.actExecuteSQLExecute(nil);
  Fast := OpenTab;
  AssertTrue(Slow <> Fast);
  Execute('select 7');
  AssertEquals(7, FirstValue);
  AssertTrue('a outra aba continua executando', Slow.Running);
  AssertFalse('fechar durante execução é recusado', frmMain.CloseQuery);
  AssertEquals('a outra aba não recebe mensagens desta', '', Slow.Messages.Text);
  frmMain.PageControl1.ActivePage := Slow;
  frmMain.PageControl1Change(nil);
  frmMain.actCancelExecutionExecute(nil);
  WaitIdle(Slow);
end;

procedure TMainFormTest.CancelaExecucao;
begin
  OpenTab;
  Tab.Editor.Text := Format(LONG_QUERY, [2000000000]);
  frmMain.actExecuteSQLExecute(nil);
  Pump(200);
  AssertTrue(frmMain.actCancelExecution.Enabled);
  frmMain.actCancelExecutionExecute(nil);
  WaitIdle(Tab);
  AssertTrue(Tab.Messages.Text, Pos('cancelada', Tab.Messages.Text) > 0);
  Execute('select 3');
  AssertEquals('a aba continua utilizável', 3, FirstValue);
end;

procedure TMainFormTest.AbandonaExecucao;
begin
  OpenTab;
  Tab.Editor.Text := Format(LONG_QUERY, [3000000]);
  frmMain.actExecuteSQLExecute(nil);
  Pump(100);
  Tab.Abandon;
  AssertFalse(Tab.Running);
  Execute('select 4');
  AssertEquals(4, FirstValue);
  { Dá tempo para a thread antiga liberar a sessão. }
  Pump(3000);
  AssertEquals('a execução antiga não interfere', 4, FirstValue);
end;

procedure TMainFormTest.Autocommit;
begin
  OpenTab;
  Execute('create table d (x integer)');
  frmMain.actAutoCommitExecute(nil);
  AssertFalse('recusado com pendências', Tab.AutoCommit);
  AssertTrue(FDialogs > 0);
  Tab.Commit;
  frmMain.actAutoCommitExecute(nil);
  AssertTrue(Tab.AutoCommit);
  Execute('insert into d values (1)');
  AssertFalse(Tab.HasPendingWork);
  OpenTab;
  AssertFalse('vale só para a aba', Tab.AutoCommit);
  Execute('select count(*) from d');
  AssertEquals(1, FirstValue);
end;

procedure TMainFormTest.ArvoreComGruposEFavoritas;
begin
  AddConnection('Zeta', 'Grupo A', True);
  AddConnection('Alfa', 'Grupo A', False);
  frmMain.LoadConnections;
  SelectConnection('Zeta');
  AssertEquals('Grupo A', frmMain.tvwConnection.Selected.Parent.Text);
  AssertEquals('favorita vem primeiro', 0, frmMain.tvwConnection.Selected.Index);
  frmMain.actFavoriteExecute(nil);
  SelectConnection('Zeta');
  AssertEquals('sem favorita, ordem alfabética', 1, frmMain.tvwConnection.Selected.Index);

  frmMain.tvwConnection.Selected := frmMain.tvwConnection.Selected.Parent;
  AssertFalse('grupo não é conexão', frmMain.actConnect.Enabled);
  frmMain.actConnectExecute(nil);
  frmMain.actDeleteConnExecute(nil);
  AssertEquals('nada foi conectado', 0, GlobalConnManager.Count);
end;

procedure TMainFormTest.RecarregarMantemConexaoAberta;
begin
  OpenTab;
  Execute('create table visivel (coluna integer)');
  Tab.Commit;
  frmMain.actRefreshExecute(nil);
  Pump(500);
  SelectConnection('Teste');
  AssertEquals(1, frmMain.tvwConnection.Selected.Count);
  AssertEquals('visivel', frmMain.tvwConnection.Selected.Items[0].Text);
  frmMain.tvwConnection.Selected.Items[0].Expand(False);
  Pump(500);
  AssertTrue(Pos('coluna', frmMain.tvwConnection.Selected.Items[0].Items[0].Text) = 1);

  frmMain.LoadConnections;
  SelectConnection('Teste');
  AssertEquals('as tabelas continuam na árvore', 1, frmMain.tvwConnection.Selected.Count);
  AssertTrue(frmMain.actDisconnect.Enabled);

  frmMain.tvwConnection.Selected := frmMain.tvwConnection.Selected.Items[0];
  AssertTrue('ações valem para a conexão da tabela', frmMain.actDisconnect.Enabled);
end;

procedure TMainFormTest.ReconectaAbaSuspensa;
begin
  OpenTab;
  Execute('select 1');
  frmMain.actDisconnectExecute(nil);
  AssertTrue(Tab.Suspended);
  AssertFalse(Tab.Session.Connected);
  AssertTrue(frmMain.actConnect.Enabled);

  Execute('select 2');
  AssertTrue('sem reconectar não executa', Tab.Suspended);
  FAnswer := mrYes;
  Execute('select 2');
  AssertFalse(Tab.Suspended);
  AssertEquals(2, FirstValue);
end;

procedure TMainFormTest.FalhaDeConexaoAvisa;
var
  Info: TConnectionInfo;
begin
  Info := TConnectionInfo.Create;
  try
    Info.aName := 'Quebrada';
    Info.aCodType := Ord(dbSQLite3);
    Info.aDatabase := FDir + 'pasta-inexistente' + PathDelim + 'x.db';
    InsertConnection(Info);
  finally
    Info.Free;
  end;
  frmMain.LoadConnections;
  SelectConnection('Quebrada');
  frmMain.actConnectExecute(nil);
  AssertFalse('estado conectando', frmMain.actConnect.Enabled);
  Pump(1500);
  AssertTrue('o erro deve ser mostrado', FDialogs > 0);
  AssertTrue('permite tentar de novo', frmMain.actConnect.Enabled);
  AssertFalse(frmMain.actDisconnect.Enabled);
end;

procedure TMainFormTest.SalvaEAbreDocumento;
var
  Format: TTextFormat;
begin
  OpenTab;
  Tab.Editor.Text := 'select ''ação''';
  Tab.Editor.Modified := True;
  AssertTrue(Tab.Modified);
  Tab.SaveToFile(FDir + 'documento.sql');
  AssertFalse(Tab.Modified);
  AssertTrue(Pos('documento.sql', Tab.Caption) = 1);

  Tab.Editor.Text := 'select 2';
  Tab.Editor.Modified := True;
  FDialogs := 0;
  frmMain.actSaveExecute(nil);
  AssertEquals('salva no mesmo arquivo sem perguntar', 0, FDialogs);
  AssertEquals('select 2', Trim(LoadTextFile(FDir + 'documento.sql', Format)));
  Tab.LoadFromFile(FDir + 'documento.sql');
  AssertEquals('select 2', Trim(Tab.Editor.Text));
end;

procedure TMainFormTest.FecharAbaComTextoPergunta;
begin
  OpenTab;
  Tab.Editor.Text := 'select 1';
  Tab.Editor.Modified := True;
  FAnswer := mrCancel;
  frmMain.actCloseExecute(nil);
  AssertEquals(1, frmMain.PageControl1.PageCount);
  FAnswer := mrNo;
  frmMain.actCloseExecute(nil);
  AssertEquals(0, frmMain.PageControl1.PageCount);
  AssertFalse(frmMain.actExecuteSQL.Enabled);
end;

procedure TMainFormTest.ComentaFormataELocaliza;
var
  Find: TFindDialog;
  i: Integer;
begin
  OpenTab;
  Tab.Editor.Text := 'select a from t where b = 1';
  Tab.Editor.CaretXY := Point(1, 1);
  frmMain.actToggleCommentExecute(nil);
  AssertEquals('-- select a from t where b = 1', Tab.Editor.Lines[0]);
  frmMain.actToggleCommentExecute(nil);
  AssertEquals('select a from t where b = 1', Tab.Editor.Lines[0]);
  Tab.Editor.CaretXY := Point(1, 1);
  frmMain.actFormatSQLExecute(nil);
  AssertEquals('SELECT a', Tab.Editor.Lines[0]);
  AssertEquals('FROM t', Tab.Editor.Lines[1]);
  Tab.Editor.Undo;
  AssertEquals('formatar pode ser desfeito', 'select a from t where b = 1', Tab.Editor.Lines[0]);

  Tab.Editor.Text := 'aa' + LineEnding + 'xx' + LineEnding + 'aa';
  Tab.Editor.CaretXY := Point(1, 1);
  Find := nil;
  for i := 0 to frmMain.ComponentCount - 1 do
    if frmMain.Components[i].ClassType = TFindDialog then
      Find := TFindDialog(frmMain.Components[i]);
  Find.FindText := 'AA';
  Find.OnFind(Find);
  AssertEquals(1, Tab.Editor.BlockBegin.Y);
  AssertEquals('aa', Tab.Editor.SelText);
  frmMain.actFindNextExecute(nil);
  AssertEquals(3, Tab.Editor.BlockBegin.Y);
  frmMain.actFindNextExecute(nil);
  AssertEquals('recomeça do início', 1, Tab.Editor.BlockBegin.Y);
  frmMain.actFindPreviousExecute(nil);
  AssertEquals('recomeça do fim', 3, Tab.Editor.BlockBegin.Y);
end;

procedure TMainFormTest.CompletaColunasDoApelido;
var
  Position, Attempt: Integer;
begin
  OpenTab;
  Execute('create table pessoa (codigo integer, nome text)');
  Tab.Commit;
  frmMain.actRefreshExecute(nil);
  Pump(500);
  Tab.Editor.Text := 'select p. from pessoa p';
  Tab.Editor.CaretXY := Point(10, 1);
  frmMain.SynCompletion1.Editor := Tab.Editor;
  { A primeira chamada pede as colunas; a seguinte já as encontra. }
  for Attempt := 1 to 2 do
  begin
    Position := 0;
    frmMain.SynCompletion1.OnSearchPosition(Position);
    Pump(500);
  end;
  AssertEquals('codigo,nome', frmMain.SynCompletion1.ItemList.CommaText);
end;

procedure TMainFormTest.RecuperaDocumento;
var
  Crashed: TRecoveryStore;
  Dir: String;
begin
  { Simula uma execução interrompida: a pasta fica sem dono. }
  Dir := RecoveryDir + 'interrompida' + PathDelim;
  ForceDirectories(Dir);
  with TStringList.Create do
  try
    SaveToFile(Dir + 'lock');
    Text := 'select ''perdido''';
    SaveToFile(Dir + '1.sql');
    Text := '[Document]' + LineEnding + 'Connection=1';
    SaveToFile(Dir + '1.ini');
  finally
    Free;
  end;
  FAnswer := mrYes;
  frmMain.RecoverDocuments;
  AssertEquals(1, frmMain.PageControl1.PageCount);
  AssertEquals('select ''perdido''', Trim(Tab.Editor.Text));
  AssertTrue(Tab.Modified);
  AssertEquals('Teste', Tab.Info.aName);
  AssertFalse('a cópia antiga é removida', DirectoryExists(Dir));

  { A cópia nova pertence a esta execução; outra não pode tomá-la. }
  Crashed := TRecoveryStore.Create(RecoveryDir);
  try
    with Crashed.LoadOrphans do
    try
      AssertEquals(0, Count);
    finally
      Free;
    end;
  finally
    Crashed.Free;
  end;
end;

procedure TMainFormTest.FormularioNaoGuardaSenha;
begin
  frmCreateConn.edtPassword.Text := 'segredo';
  frmCreateConn.edtName.Text := 'antigo';
  frmCreateConn.FormHide(nil);
  AssertEquals('', frmCreateConn.edtPassword.Text);
  frmCreateConn.FormShow(nil);
  AssertEquals('', frmCreateConn.edtName.Text);
end;

procedure TMainFormTest.FormularioTestaConexao;
begin
  frmCreateConn.FormShow(nil);
  frmCreateConn.cbbType.ItemIndex := frmCreateConn.cbbType.Items.IndexOfObject(TObject(PtrInt(Ord(dbSQLite3))));
  frmCreateConn.cbbTypeChange(nil);
  AssertFalse('SQLite não pede biblioteca', frmCreateConn.edtLibrary.Enabled);
  frmCreateConn.edtName.Text := 'nova';
  frmCreateConn.edtDatabase.Text := FDir + 'usuario.db';
  frmCreateConn.btnTestClick(nil);
  AssertFalse(frmCreateConn.btnTest.Enabled);
  Pump(1000);
  AssertTrue(frmCreateConn.btnTest.Enabled);
  AssertTrue('o resultado deve ser mostrado', FDialogs > 0);

  { Fechar a tela durante o teste ignora a resposta. }
  FDialogs := 0;
  frmCreateConn.btnTestClick(nil);
  frmCreateConn.FormHide(nil);
  Pump(700);
  AssertEquals(0, FDialogs);
end;

procedure TMainFormTest.PreferenciasRecusamAtalhoRepetido;
var
  Defaults: TStringList;
  Form: TfrmPreferences;
  Loaded: TSettings;
begin
  Defaults := TStringList.Create;
  Form := nil;
  Loaded := TSettings.Create;
  try
    Defaults.Add('actExecuteSQL=F5');
    Form := TfrmPreferences.CreateFor(frmMain.Settings, frmMain.ActionList1, Defaults);
    AssertTrue(Form.Apply);
    Form.List.Items[0].SubItems[0] := 'F9';
    Form.List.Items[1].SubItems[0] := 'F9';
    AssertFalse(Form.Apply);
    Form.List.Items[1].SubItems[0] := '';
    AssertTrue(Form.Apply);
    frmMain.Settings.Save(SettingsFile);
    Loaded.Load(SettingsFile);
    AssertEquals('F9', Loaded.GetShortCut(frmMain.ActionList1.Actions[0].Name, ''));
  finally
    Loaded.Free;
    Form.Free;
    Defaults.Free;
  end;
end;

initialization
  RegisterClass(TPairSplitterSide);
  RegisterTest(TMainFormTest);

end.
