unit test_mainform;

{$mode objfpc}{$H+}

{ Fluxo pela tela principal, com um banco SQLite temporário. }

interface

uses
  Classes, fpcunit, testregistry, ExtCtrls, ComCtrls, PairSplitter, Controls, udbtypes, ueditortab;

type
  TMainFormTest = class(TTestCase)
  private
    FDir: String;
    FDialogs: Integer;
    FAnswer: Integer;
    FDialogTimer: TTimer;
    FRunHistory: Boolean;    // responde ao histórico com Executar de novo
    procedure AnswerDialog(Sender: TObject);
    procedure AddConnection(const aName, aGroup: String; aFavorite: Boolean);
    procedure SelectConnection(const aName: String);
    procedure Pump(aMilliseconds: Integer);
    procedure WaitIdle(aTab: TEditorTab);
    procedure Execute(const aSQL: String);
    function OpenTab: TEditorTab;
    function Tab: TEditorTab;
    function FirstValue: Integer;
    { Expande o nó e devolve o filho que começa com aText. }
    function Child(aNode: TTreeNode; const aText: String): TTreeNode;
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
    procedure NavegaEGeraScripts;
    procedure GeraComandosDeAlteracao;
    procedure RegistraNoHistorico;
    procedure ReexecutaDoHistorico;
    procedure ReexecutaPelaJanela;
    procedure ExpandeSnippet;
    procedure EditaFavoritas;
    procedure ExportaPelaAba;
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
  SysUtils, Forms, Dialogs, umain, ucreateconn, uconnstore, uinternaldb, utils, upaths, urecovery,
  usettings, upreferences, utextfile, uexport, uexportform, uhistory, uhistorystore, usavedsql, usavedsqlform;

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
    if FRunHistory and (Screen.ActiveCustomForm is TfrmHistory) then
    begin
      TfrmHistory(Screen.ActiveCustomForm).btnRunClick(nil);
      Exit;
    end;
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
    if (TObject(frmMain.tvwConnection.Items[i].Data) is TConnectionInfo) and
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

function TMainFormTest.Child(aNode: TTreeNode; const aText: String): TTreeNode;
var
  i: Integer;
begin
  aNode.Expand(False);
  Pump(300);
  for i := 0 to aNode.Count - 1 do
    if Pos(aText, aNode.Items[i].Text) = 1 then
      Exit(aNode.Items[i]);
  Fail(aText + ' não encontrado em ' + aNode.Text);
end;

procedure TMainFormTest.RecarregarMantemConexaoAberta;
begin
  OpenTab;
  Execute('create table visivel (coluna integer)');
  Tab.Commit;
  SelectConnection('Teste');
  AssertEquals('visivel', Child(Child(frmMain.tvwConnection.Selected, 'Tabelas'), 'visivel').Text);

  frmMain.LoadConnections;
  SelectConnection('Teste');
  AssertTrue('os objetos continuam na árvore', frmMain.tvwConnection.Selected.Count > 0);
  AssertTrue(frmMain.actDisconnect.Enabled);
  frmMain.tvwConnection.Selected := Child(Child(frmMain.tvwConnection.Selected, 'Tabelas'), 'visivel');
  AssertTrue('ações valem para a conexão da tabela', frmMain.actDisconnect.Enabled);
end;

procedure TMainFormTest.NavegaEGeraScripts;
var
  Table: TTreeNode;
  Tree: TTreeView;
begin
  OpenTab;
  Execute('create table t1 (codigo integer primary key, nome text); create index ix1 on t1 (nome); ' +
    'create view v1 as select 1 as um;');
  Tab.Commit;
  Tree := frmMain.tvwConnection;
  SelectConnection('Teste');
  AssertFalse('conexão não tem DDL', frmMain.actGetDDL.Enabled);
  Child(Tree.Selected, 'Views');
  Table := Child(Child(Tree.Selected, 'Tabelas'), 't1');
  AssertEquals('Tabelas (1)', Table.Parent.Text);
  AssertEquals('nome : TEXT', Child(Child(Table, 'Colunas'), 'nome').Text);
  Child(Child(Table, 'Índices'), 'ix1');
  AssertEquals('(vazio)', Child(Child(Table, 'Triggers'), '(').Text);

  Tree.Selected := Table;
  AssertTrue(frmMain.actGetDDL.Enabled);
  frmMain.actCopyNameExecute(nil);
  frmMain.actGenerateSelectExecute(nil);
  Pump(400);
  AssertEquals(2, frmMain.PageControl1.PageCount);
  AssertTrue(Tab.Editor.Text, Pos('FROM "t1";', Tab.Editor.Text) > 0);
  AssertFalse('texto gerado não pede para salvar', Tab.Modified);
  frmMain.actGetDDLExecute(nil);
  Pump(400);
  AssertTrue(Pos('create table t1', LowerCase(Tab.Editor.Text)) > 0);
  AssertTrue('inclui os índices', Pos('create index ix1', LowerCase(Tab.Editor.Text)) > 0);

  Tree.Selected := Table;
  frmMain.actCopyDDLExecute(nil);
  Pump(400);
  AssertEquals('copiar não abre aba', 3, frmMain.PageControl1.PageCount);
  frmMain.PageControl1.ActivePageIndex := 0;
  Execute('insert into t1 values (7, ''sete'')');
  Tab.Commit;
  frmMain.actOpenTableExecute(nil);
  Pump(900);
  AssertEquals(4, frmMain.PageControl1.PageCount);
  AssertEquals('os dados são exibidos', 7, FirstValue);

  { Atualizar relê só a categoria e mantém a árvore aberta. }
  Execute('create table t2 (x integer)');
  Tab.Commit;
  frmMain.actRefreshExecute(nil);
  Pump(500);
  SelectConnection('Teste');
  AssertTrue(Tree.Selected.Expanded);
  Child(Child(Tree.Selected, 'Tabelas'), 't2');

  { Objeto que sumiu: avisa em vez de abrir uma aba vazia. }
  Tree.Selected := Child(Child(Tree.Selected, 'Tabelas'), 't2');
  Execute('drop table t2');
  Tab.Commit;
  FDialogs := 0;
  frmMain.actGetDDLExecute(nil);
  Pump(700);
  AssertTrue('o erro deve ser mostrado', FDialogs > 0);
  AssertEquals(4, frmMain.PageControl1.PageCount);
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

procedure TMainFormTest.GeraComandosDeAlteracao;
var
  Tree: TTreeView;
  Table: TTreeNode;

  function Generated: String;
  begin
    Pump(400);
    Result := StringReplace(Tab.Editor.Text, LineEnding, ' ', [rfReplaceAll]);
    Tree.Selected := Table;
  end;

begin
  OpenTab;
  Execute('create table t1 (a integer, b text, c integer generated always as (a * 2), "D e" text, primary key (a, "D e"))');
  Tab.Commit;
  Tree := frmMain.tvwConnection;
  SelectConnection('Teste');
  Table := Child(Child(Tree.Selected, 'Tabelas'), 't1');
  Tree.Selected := Table;
  frmMain.actGenerateInsertExecute(nil);
  AssertEquals('INSERT INTO "t1" (   "a",   "b",   "D e" ) VALUES (   <a>,   <b>,   <D e> );', TrimRight(Generated));
  frmMain.actGenerateUpdateExecute(nil);
  AssertEquals('UPDATE "t1" SET "b" = <b> WHERE "a" = <a>   AND "D e" = <D e>;', TrimRight(Generated));
  frmMain.actGenerateDeleteExecute(nil);
  AssertEquals('DELETE FROM "t1" WHERE "a" = <a>   AND "D e" = <D e>;', TrimRight(Generated));
  frmMain.actExecuteSQLExecute(nil);
  WaitIdle(Tab);
  AssertTrue('o modelo não executa sem ser preenchido', Tab.LastEntry.Status = hsError);
end;

procedure TMainFormTest.RegistraNoHistorico;
var
  Found: THistoryEntries;
  Form: TfrmHistory;
begin
  OpenTab;
  Execute('select 1 -- um' + LineEnding + 'union select 2');
  Execute('select * from nao_existe');
  frmMain.Settings.KeepHistory := False;
  Execute('select 3');
  frmMain.Settings.KeepHistory := True;
  Found := LoadHistory(Default(THistoryFilter), 10);
  AssertEquals(2, Length(Found));
  AssertTrue(Found[0].Status = hsError);
  AssertTrue(Pos('nao_existe', Found[0].ErrorText) > 0);
  AssertTrue(Found[1].Status = hsSuccess);
  AssertEquals(2, Found[1].Rows);
  AssertEquals(Tab.Info.aCodConn, Found[1].ConnCode);
  AssertEquals(Tab.LastEntry.Session, Found[1].Session);

  Form := TfrmHistory.CreateFor(Tab.Info.aCodConn, 'Teste', Tab.LastEntry.Session);
  try
    AssertEquals(2, Form.lvwHistory.Items.Count);
    Form.cbbStatus.ItemIndex := 1;
    Form.Reload;
    AssertEquals(1, Form.lvwHistory.Items.Count);
    AssertEquals('select 1 -- um' + LineEnding + 'union select 2', TrimRight(Form.SelectedText));
    AssertTrue(Form.btnRun.Enabled);
    Form.cbbStatus.ItemIndex := 0;
    Form.edtSearch.Text := 'nada disso';
    Form.Reload;
    AssertEquals(0, Form.lvwHistory.Items.Count);
    AssertFalse(Form.btnInsert.Enabled);
    Form.edtSearch.Text := '';
    Form.Reload;
    { A resposta padrão dos testes é "não". }
    Form.btnClearClick(nil);
    AssertEquals(2, Form.lvwHistory.Items.Count);
    FAnswer := mrYes;
    Form.btnClearClick(nil);
    AssertEquals(0, Form.lvwHistory.Items.Count);
  finally
    Form.Free;
  end;
end;

procedure TMainFormTest.ReexecutaDoHistorico;
var
  Item: THistoryEntry;
begin
  OpenTab;
  Execute('create table h (x integer)');
  Tab.Commit;
  { Um comando com senha pode ser consultado, mas não executado de novo. }
  Item := Tab.LastEntry;
  Item.SQL := 'alter user u identified by s3gredo';
  AddHistoryEntry(Item);
  with TfrmHistory.CreateFor(Tab.Info.aCodConn, 'Teste', '') do
  try
    lvwHistory.HandleNeeded;
    AssertFalse(btnRun.Enabled);
    AssertFalse(btnFavorite.Enabled);
    AssertFalse('sem aba não há onde inserir', btnInsert.Enabled);
    lvwHistory.Items[1].Selected := True;
    AssertTrue(btnRun.Enabled);
    btnRunClick(nil);
    AssertTrue(Action = haRun);
    AssertEquals('create table h (x integer)', TrimRight(SelectedText));
  finally
    Free;
  end;
end;

procedure TMainFormTest.ReexecutaPelaJanela;
var
  Pages: Integer;
begin
  OpenTab;
  Execute('create table h (x integer)');
  Execute('insert into h values (1)');
  Tab.Commit;
  Execute('select count(*) from h');
  Tab.Commit;
  { Com a conexão fechada, ela é reaberta. }
  SelectConnection('Teste');
  FAnswer := mrYes;
  frmMain.actDisconnectExecute(nil);
  Pages := frmMain.PageControl1.PageCount;
  FRunHistory := True;
  frmMain.actQueryHistoryExecute(nil);
  AssertEquals('abre em outra aba', Pages + 1, frmMain.PageControl1.PageCount);
  WaitIdle(Tab);
  AssertEquals(1, FirstValue);
  AssertEquals('select count(*) from h', TrimRight(Tab.Editor.Text));

  { O que altera dados pede confirmação. }
  Execute('delete from h');
  Tab.Rollback;
  Pages := frmMain.PageControl1.PageCount;
  FAnswer := mrNo;
  frmMain.actQueryHistoryExecute(nil);
  AssertEquals(Pages, frmMain.PageControl1.PageCount);
  FAnswer := mrYes;
  frmMain.actQueryHistoryExecute(nil);
  WaitIdle(Tab);
  AssertEquals(Pages + 1, frmMain.PageControl1.PageCount);
  AssertTrue(Tab.LastEntry.Status = hsSuccess);
  AssertEquals(1, Tab.LastEntry.Rows);
end;

procedure TMainFormTest.ExpandeSnippet;
var
  Item: TSavedSQL;
begin
  OpenTab;
  Item := TSavedSQL.Create;
  try
    Item.Kind := skSnippet;
    Item.Name := 'Bloco';
    Item.Abbreviation := 'blc';
    Item.SQL := 'case' + LineEnding + '  when ${cursor} then 1' + LineEnding + 'end';
    SaveSavedSQL(Item);
  finally
    Item.Free;
  end;
  Tab.Editor.Text := 'select é,' + LineEnding + '  blc from t';
  Tab.Editor.LogicalCaretXY := Point(6, 2);
  frmMain.actSnippetsExecute(nil);
  AssertEquals('select é,' + LineEnding + '  case' + LineEnding + '    when  then 1' + LineEnding + '  end from t',
    TrimRight(Tab.Editor.Text));
  AssertEquals(3, Tab.Editor.LogicalCaretXY.Y);
  AssertEquals(10, Tab.Editor.LogicalCaretXY.X);
  Tab.Editor.Undo;
  AssertEquals('desfaz de uma vez', 'select é,' + LineEnding + '  blc from t', TrimRight(Tab.Editor.Text));
end;

procedure TMainFormTest.EditaFavoritas;
var
  Form: TfrmSavedSQL;
  Scopes: TStringList;
begin
  Scopes := TStringList.Create;
  Scopes.AddObject('Teste', TObject(PtrInt(1)));
  Form := TfrmSavedSQL.CreateFor(skFavorite, Scopes, 1, True);
  try
    AssertEquals(0, Form.List.Items.Count);
    Form.NameEdit.Text := 'Primeira';
    Form.TextMemo.Text := 'select 1';
    { Fechar com alterações pergunta; "sim" salva. }
    FAnswer := mrYes;
    AssertTrue(Form.CloseQuery);
    AssertTrue('deveria perguntar', FDialogs > 0);
    AssertEquals(1, Form.List.Items.Count);
    FDialogs := 0;
    AssertTrue(Form.CloseQuery);
    AssertEquals('sem alterações não pergunta', 0, FDialogs);
    Form.InsertButton.Click;
    AssertTrue(Form.Action = saInsert);
    AssertEquals('select 1', TrimRight(Form.Current.SQL));
    AssertEquals(1, Form.Current.Scope);
  finally
    Form.Free;
    Scopes.Free;
  end;
end;

procedure TMainFormTest.ExportaPelaAba;
var
  Options: TExportOptions;
  FileName: String;
  Lines: TStringList;
  Form: TfrmExport;

  procedure Export(aAll: Boolean);
  begin
    Tab.ExportResult(Tab.ActiveResult, CreateExporter(FileName, Options), aAll);
    WaitIdle(Tab);
    Lines.LoadFromFile(FileName);
  end;

begin
  FileName := FDir + 'exportado.csv';
  Options := DefaultExportOptions;
  Options.Mark := False;
  frmMain.Settings.MaxRows := 100;
  OpenTab;
  AssertFalse(frmMain.actExport.Enabled);
  Execute('with recursive n(x) as (select 1 union all select x + 1 from n where x < 5000) select x from n');
  AssertTrue(frmMain.actExport.Enabled);
  AssertTrue(Tab.ActiveResult.Truncated);
  Lines := TStringList.Create;
  try
    Tab.ActiveResult.Data.RecNo := 40;
    Export(False);
    AssertEquals(101, Lines.Count);
    AssertEquals('100', Lines[100]);
    AssertEquals('a posição na grade não muda', 40, Tab.ActiveResult.Data.RecNo);
    Export(True);
    AssertEquals('todas, sem carregá-las', 5001, Lines.Count);
    AssertEquals(100, Tab.ActiveResult.Data.RecordCount);
    AssertTrue(Tab.Messages.Text, Pos('5000 linha(s) exportada(s)', Tab.Messages.Text) > 0);
    AssertEquals('exportar não entra no histórico', 1, Length(LoadHistory(Default(THistoryFilter), 10)));

    { Cancelar no meio preserva o arquivo anterior. }
    Execute(Format(LONG_QUERY, [100]));
    Execute('with recursive n(x) as (select 1 union all select x + 1 from n where x < 200000000) select x from n');
    Tab.ExportResult(Tab.ActiveResult, CreateExporter(FileName, Options), True);
    Pump(300);
    AssertTrue(Tab.Running);
    Tab.Cancel;
    WaitIdle(Tab);
    AssertTrue(Tab.Messages.Text, Pos('Exportação cancelada', Tab.Messages.Text) > 0);
    Lines.LoadFromFile(FileName);
    AssertEquals(5001, Lines.Count);
    AssertFalse('restou arquivo temporário', FileExists(FileName + '.1.part'));
  finally
    Lines.Free;
    DeleteFile(FileName);
  end;

  Form := TfrmExport.CreateFor(Options, 100, True, False);
  try
    AssertFalse('sem poder refazer, só as carregadas', Form.AllRows);
    Form.FormatBox.ItemIndex := Ord(efSQL);
    Form.FormatBox.OnChange(nil);
    AssertTrue(Form.TableEdit.Enabled);
    AssertFalse(Form.SeparatorBox.Enabled);
    Form.ReadOptions(Options);
    AssertTrue(Options.Format = efSQL);
  finally
    Form.Free;
  end;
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
