unit umain;

{$mode objfpc}{$H+}

interface

uses
  Classes, SysUtils, Math, LazUTF8, Forms, Controls, Graphics, Dialogs, StdCtrls,
  ComCtrls, ExtCtrls, SynEdit, SynEditTypes,
  SynCompletion, LCLType, Menus, ActnList, udbtypes, umetadata, ucatalog, ueditortab, usettings, urecovery, uexport;

type

  { TfrmMain }

  TfrmMain = class(TForm)
    stbMain: TStatusBar;
    pnlExplorer: TPanel;
    tvwConnection: TTreeView;
    tbrTree: TToolBar;
    tbtnNewConn: TToolButton;
    tbtnEditConn: TToolButton;
    tbtnCopyConn: TToolButton;
    tbtnDeleteConn: TToolButton;
    tbtnConnect: TToolButton;
    tbtnDisconnect: TToolButton;
    tbtnRefresh: TToolButton;
    tbtnTreeSep1: TToolButton;
    tbtnEditSQL: TToolButton;
    splExplorer: TSplitter;
    pnlMain: TPanel;
    tbrMain: TToolBar;
    tbtnNew: TToolButton;
    tbtnOpen: TToolButton;
    tbtnSave: TToolButton;
    tbtnMainSep1: TToolButton;
    tbtnExecuteSQL: TToolButton;
    tbtnCancelExecution: TToolButton;
    tbtnMainSep2: TToolButton;
    tbtnCommit: TToolButton;
    tbtnRollback: TToolButton;
    tbtnMainSep3: TToolButton;
    tbtnFormatSQL: TToolButton;
    tbtnFind: TToolButton;
    tbtnMainSep4: TToolButton;
    tbtnExport: TToolButton;
    tbtnQueryHistory: TToolButton;
    tbtnSavedQueries: TToolButton;
    tbtnSnippets: TToolButton;
    pnlEditors: TPanel;
    pgcEditors: TPageControl;
    dlgFont: TFontDialog;
    dlgOpen: TOpenDialog;
    dlgSave: TSaveDialog;
    tmrCompletion: TTimer;
    tmrExecution: TTimer;
    cmpSQL: TSynCompletion;
    pmnTree: TPopupMenu;
    popOpenTable: TMenuItem;
    popGenerateSelect: TMenuItem;
    popGenerateInsert: TMenuItem;
    popGenerateUpdate: TMenuItem;
    popGenerateDelete: TMenuItem;
    popGetDDL: TMenuItem;
    popCopyDDL: TMenuItem;
    popCopyName: TMenuItem;
    sepTree1: TMenuItem;
    popConnect: TMenuItem;
    popDisconnect: TMenuItem;
    popReconnect: TMenuItem;
    popRefresh: TMenuItem;
    sepTree2: TMenuItem;
    popEditSQL: TMenuItem;
    sepTree3: TMenuItem;
    popNewConn: TMenuItem;
    popDeleteConn: TMenuItem;
    popEditConn: TMenuItem;
    popCopyConn: TMenuItem;
    popFavorite: TMenuItem;
    mmnMain: TMainMenu;
    mnuFile: TMenuItem;
    mniNew: TMenuItem;
    sepFile1: TMenuItem;
    mniOpen: TMenuItem;
    mniSave: TMenuItem;
    mniSaveAs: TMenuItem;
    sepFile2: TMenuItem;
    mniClose: TMenuItem;
    mnuEdit: TMenuItem;
    mniUndo: TMenuItem;
    mniRedo: TMenuItem;
    sepEdit1: TMenuItem;
    mniPaste: TMenuItem;
    mniCopy: TMenuItem;
    mniCut: TMenuItem;
    sepEdit2: TMenuItem;
    mniFind: TMenuItem;
    mniReplace: TMenuItem;
    mniFindNext: TMenuItem;
    mniFindPrevious: TMenuItem;
    mniGoToLine: TMenuItem;
    sepEdit3: TMenuItem;
    mniToggleComment: TMenuItem;
    mniIndent: TMenuItem;
    mniUnindent: TMenuItem;
    mniFormatSQL: TMenuItem;
    sepEdit4: TMenuItem;
    mniFont: TMenuItem;
    mniPreferences: TMenuItem;
    mnuView: TMenuItem;
    mniShowExplorer: TMenuItem;
    mniShowMessages: TMenuItem;
    mniResultsBeside: TMenuItem;
    mnuConnection: TMenuItem;
    mniNewConn: TMenuItem;
    mniEditConn: TMenuItem;
    mniDeleteConn: TMenuItem;
    mniCopyConn: TMenuItem;
    sepConnection1: TMenuItem;
    mniConnect: TMenuItem;
    mniDisconnect: TMenuItem;
    mniReconnect: TMenuItem;
    mniRefresh: TMenuItem;
    sepConnection2: TMenuItem;
    mniOpenTable: TMenuItem;
    mniGenerateSelect: TMenuItem;
    mniGenerateInsert: TMenuItem;
    mniGenerateUpdate: TMenuItem;
    mniGenerateDelete: TMenuItem;
    mniGetDDL: TMenuItem;
    mniCopyDDL: TMenuItem;
    mniCopyName: TMenuItem;
    sepConnection3: TMenuItem;
    mniFavorite: TMenuItem;
    mniEditSQL: TMenuItem;
    mnuSQL: TMenuItem;
    mniExecuteSQL: TMenuItem;
    mniExecuteCurrent: TMenuItem;
    mniScriptExecute: TMenuItem;
    mniCancelExecution: TMenuItem;
    sepSQL1: TMenuItem;
    mniCommit: TMenuItem;
    mniRollback: TMenuItem;
    mniAutoCommit: TMenuItem;
    sepSQL2: TMenuItem;
    mniQueryHistory: TMenuItem;
    mniSavedQueries: TMenuItem;
    mniSaveQuery: TMenuItem;
    mniSnippets: TMenuItem;
    sepSQL3: TMenuItem;
    mniExport: TMenuItem;
    mnuHelp: TMenuItem;
    mniAbout: TMenuItem;
    aclMain: TActionList;
    actNewConn: TAction;
    actEditConn: TAction;
    actDeleteConn: TAction;
    actCopyConn: TAction;
    actExecuteSQL: TAction;
    actCommit: TAction;
    actRollback: TAction;
    actUndo: TAction;
    actRedo: TAction;
    actPaste: TAction;
    actCopy: TAction;
    actCut: TAction;
    actNew: TAction;
    actOpen: TAction;
    actSave: TAction;
    actSaveAs: TAction;
    actClose: TAction;
    actConnect: TAction;
    actDisconnect: TAction;
    actScriptExecute: TAction;
    actEditSQL: TAction;
    actQueryHistory: TAction;
    actExport: TAction;
    actSavedQueries: TAction;
    actSaveQuery: TAction;
    actSnippets: TAction;
    actCancelExecution: TAction;
    actExecuteCurrent: TAction;
    actReconnect: TAction;
    actRefresh: TAction;
    actFavorite: TAction;
    actFind: TAction;
    actReplace: TAction;
    actFindNext: TAction;
    actFindPrevious: TAction;
    actGoToLine: TAction;
    actToggleComment: TAction;
    actIndent: TAction;
    actUnindent: TAction;
    actFormatSQL: TAction;
    actAutoCommit: TAction;
    actPreferences: TAction;
    actOpenTable: TAction;
    actCopyDDL: TAction;
    actGenerateSelect: TAction;
    actGenerateInsert: TAction;
    actGenerateUpdate: TAction;
    actGenerateDelete: TAction;
    actGetDDL: TAction;
    actCopyName: TAction;
    actFont: TAction;
    actAbout: TAction;
    actShowExplorer: TAction;
    actShowMessages: TAction;
    actResultsBeside: TAction;
    pmnExecute: TPopupMenu;
    popScriptExecute: TMenuItem;
    procedure actCommitExecute(Sender: TObject);
    procedure actConnectExecute(Sender: TObject);
    procedure actCopyConnExecute(Sender: TObject);
    procedure actDeleteConnExecute(Sender: TObject);
    procedure actDisconnectExecute(Sender: TObject);
    procedure actEditConnExecute(Sender: TObject);
    procedure actEditSQLExecute(Sender: TObject);
    procedure actExecuteSQLExecute(Sender: TObject);
    procedure actNewConnExecute(Sender: TObject);
    procedure actRollbackExecute(Sender: TObject);
    procedure actScriptExecuteExecute(Sender: TObject);
    procedure actNewExecute(Sender: TObject);
    procedure actCloseExecute(Sender: TObject);
    procedure actOpenExecute(Sender: TObject);
    procedure actSaveExecute(Sender: TObject);
    procedure actSaveAsExecute(Sender: TObject);
    procedure actUndoExecute(Sender: TObject);
    procedure actRedoExecute(Sender: TObject);
    procedure actCopyExecute(Sender: TObject);
    procedure actPasteExecute(Sender: TObject);
    procedure actCutExecute(Sender: TObject);
    procedure actQueryHistoryExecute(Sender: TObject);
    procedure actExportExecute(Sender: TObject);
    procedure actSavedQueriesExecute(Sender: TObject);
    procedure actSaveQueryExecute(Sender: TObject);
    procedure actSnippetsExecute(Sender: TObject);
    procedure actGenerateInsertExecute(Sender: TObject);
    procedure actGenerateUpdateExecute(Sender: TObject);
    procedure actGenerateDeleteExecute(Sender: TObject);
    procedure actCancelExecutionExecute(Sender: TObject);
    procedure tmrExecutionTimer(Sender: TObject);
    procedure tvwConnectionExpanding(Sender: TObject; Node: TTreeNode; var AllowExpansion: Boolean);
    procedure FormClose(Sender: TObject; var CloseAction: TCloseAction);
    procedure FormCloseQuery(Sender: TObject; var CanClose: Boolean);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure actFontExecute(Sender: TObject);
    procedure actAboutExecute(Sender: TObject);
    procedure tmrCompletionTimer(Sender: TObject);
    procedure tvwConnectionDblClick(Sender: TObject);
    procedure tvwConnectionSelectionChanged(Sender: TObject);
    procedure pgcEditorsChange(Sender: TObject);
    procedure actExecuteCurrentExecute(Sender: TObject);
    procedure actGenerateSelectExecute(Sender: TObject);
    procedure actGetDDLExecute(Sender: TObject);
    procedure actOpenTableExecute(Sender: TObject);
    procedure actCopyDDLExecute(Sender: TObject);
    procedure actCopyNameExecute(Sender: TObject);
    procedure actReconnectExecute(Sender: TObject);
    procedure actRefreshExecute(Sender: TObject);
    procedure actFavoriteExecute(Sender: TObject);
    procedure actFindExecute(Sender: TObject);
    procedure actReplaceExecute(Sender: TObject);
    procedure actFindNextExecute(Sender: TObject);
    procedure actFindPreviousExecute(Sender: TObject);
    procedure actGoToLineExecute(Sender: TObject);
    procedure actToggleCommentExecute(Sender: TObject);
    procedure actIndentExecute(Sender: TObject);
    procedure actUnindentExecute(Sender: TObject);
    procedure actFormatSQLExecute(Sender: TObject);
    procedure actAutoCommitExecute(Sender: TObject);
    procedure actPreferencesExecute(Sender: TObject);
    procedure actShowExplorerExecute(Sender: TObject);
    procedure actShowMessagesExecute(Sender: TObject);
    procedure actResultsBesideExecute(Sender: TObject);
    procedure stbMainDrawPanel(StatusBar: TStatusBar; Panel: TStatusPanel; const Rect: TRect);
  private
    FSettings: TSettings;
    FExportOptions: TExportOptions;    // últimas escolhas
    FRecovery: TRecoveryStore;
    FRecoveryTimer: TTimer;
    { Palavras-chave definidas no formulário; tabelas e colunas são somadas a elas. }
    FKeywords: TStringList;
    FDefaultShortCuts: TStringList;
    FFindDialog: TFindDialog;
    FReplaceDialog: TReplaceDialog;
    FSearchText: String;
    FSearchOptions: TSynSearchOptions;
    FConnectionErrors, FScriptErrors: TStringList;
    { A última busca não achou nada; talvez as colunas ainda estejam a caminho. }
    FCompletionWaiting: Boolean;
    { Árvore de conexões }
    function ConnectionNode(aNode: TTreeNode): TTreeNode;
    function SelectedInfo: TConnectionInfo;
    function FindConnectionNode(aCodConn: Integer): TTreeNode;
    function FindInfo(aCodConn: Integer): TConnectionInfo;
    procedure DrawTreeItem(Sender: TCustomTreeView; Node: TTreeNode; State: TCustomDrawState;
      var DefaultDraw: Boolean);
    procedure TreeDeletion(Sender: TObject; Node: TTreeNode);
    procedure MetadataChanged(aService: TMetadataService; const aKey: String);
    procedure ScriptReady(aService: TMetadataService; aScript: TScriptKind; const aText, aError: String);
    { Conexão aberta do nó selecionado, ou nil. }
    function SelectedService: TMetadataService;
    procedure RequestScript(aScript: TScriptKind);
    procedure ShowConnectionErrors(Data: PtrInt);
    procedure ClearConnections;
    procedure OpenConnection(aInfo: TConnectionInfo);
    procedure DropConnection(aCodConn: Integer);
    { Abas; aCodConn = 0 considera todas. }
    function GetTab(aIndex: Integer): TEditorTab;
    function ActiveTab: TEditorTab;
    function PendingTabs(aCodConn: Integer): String;
    function CanDropConnection(aCodConn: Integer): Boolean;
    function CanCloseTab(aTab: TEditorTab): Boolean;
    procedure TabStateChanged(Sender: TObject);
    procedure TabExecuted(Sender: TObject);
    procedure ExecuteActive(aScope: TExecScope);
    procedure UpdateActions; reintroduce;
    procedure UpdateConnectionIcons;
    procedure UpdateStatus;
    procedure ApplyPanels;
    { Documentos }
    procedure OpenDocument(const aFileName: String);
    function SaveTab(aTab: TEditorTab; aAskName: Boolean): Boolean;
    procedure RecoveryTick(Sender: TObject);
    { Busca }
    procedure FindDialogFind(Sender: TObject);
    procedure ReplaceDialogReplace(Sender: TObject);
    function SearchNext(aBackwards: Boolean): Boolean;
    { Autocompletar }
    procedure CompletionExecute(Sender: TObject);
    procedure CompletionSearch(var aPosition: Integer);
    procedure EditorKeyPress(Sender: TObject; var Key: Char);
    { Histórico, favoritas e snippets }
    procedure RunAgain(aInfo: TConnectionInfo; const aSQL: String);
    procedure InsertSnippet(aSnippet: TObject; aReplace: Integer);
    procedure ApplyShortCuts;
    procedure SaveWindowLayout;
    procedure LoadWindowLayout;
  protected
    procedure CreateWnd; override;
  public
    procedure LoadConnections;
    function NewTab(aInfo: TConnectionInfo): TEditorTab;
    { Abre uma aba com texto que pode ser descartado sem aviso. }
    function OpenQuery(aInfo: TConnectionInfo; const aSQL: String): TEditorTab;
    procedure PurgeOldHistory;
    { Oferece os documentos de uma execução interrompida. }
    procedure RecoverDocuments;
    property Settings: TSettings read FSettings;
    property Tabs[aIndex: Integer]: TEditorTab read GetTab;
  end;

var
  frmMain: TfrmMain;
  GlobalConnManager: TConnectionManager;

implementation

{$R *.lfm}

uses
  ucocoa, umenubar, Contnrs, IniFiles, DB, Clipbrd, LCLProc, LResources, SynEditKeyCmds, ucreateconn, uabout, uhistory, uconnstore, uhistorystore, ulog, upaths,
  usavedsql, usqltext, usqlformat, usnippets, uexplorer, ucompletion, upreferences, uexportform, usavedsqlform,
  uicons, umessages, utheme;

const
  FAVORITE_MARK = '★ ';

  DEFAULT_SHORTCUTS: array[0..25] of String = (
    'actExecuteSQL=F5', 'actExecuteCurrent=Ctrl+Enter', 'actScriptExecute=Shift+F5', 'actCancelExecution=Shift+Esc',
    'actNew=Ctrl+N', 'actOpen=Ctrl+O', 'actSave=Ctrl+S', 'actSaveAs=Ctrl+Shift+S', 'actClose=Ctrl+F4',
    'actFind=Ctrl+F', 'actReplace=Ctrl+H', 'actFindNext=F3', 'actFindPrevious=Shift+F3', 'actGoToLine=Ctrl+G',
    'actToggleComment=Ctrl+K', 'actFormatSQL=Ctrl+Shift+F', 'actPreferences=', 'actCommit=', 'actRollback=',
    'actQueryHistory=Ctrl+Shift+H', 'actExport=Ctrl+E', 'actSavedQueries=Ctrl+Shift+B', 'actSaveQuery=Ctrl+D', 'actSnippets=Ctrl+J',
    'actShowExplorer=Ctrl+Shift+E', 'actShowMessages=Ctrl+Shift+M');

  ACTION_ICONS: array[0..54] of String = (
    'actNewConn=conn-new', 'actEditConn=conn-edit', 'actDeleteConn=conn-delete', 'actCopyConn=conn-copy',
    'actConnect=connect', 'actDisconnect=disconnect', 'actReconnect=reconnect', 'actRefresh=refresh',
    'actFavorite=favorite', 'actExecuteSQL=execute', 'actExecuteCurrent=execute-current',
    'actScriptExecute=execute-script', 'actCancelExecution=cancel', 'actCommit=commit', 'actRollback=rollback',
    'actAutoCommit=autocommit', 'actNew=new', 'actOpen=open', 'actSave=save', 'actSaveAs=save-as',
    'actClose=close', 'actEditSQL=sql-editor', 'actUndo=undo', 'actRedo=redo', 'actPaste=paste', 'actCopy=copy',
    'actCut=cut', 'actFind=find', 'actReplace=replace', 'actFindNext=find-next', 'actFindPrevious=find-previous',
    'actGoToLine=goto-line', 'actToggleComment=comment', 'actIndent=indent', 'actUnindent=unindent',
    'actFormatSQL=format', 'actFont=font', 'actPreferences=preferences', 'actShowExplorer=explorer',
    'actShowMessages=messages', 'actResultsBeside=results', 'actQueryHistory=history', 'actSavedQueries=favorites',
    'actSaveQuery=favorite-add', 'actSnippets=snippets', 'actExport=export', 'actOpenTable=open-table',
    'actGenerateSelect=select', 'actGenerateInsert=insert', 'actGenerateUpdate=update', 'actGenerateDelete=delete',
    'actGetDDL=ddl', 'actCopyDDL=copy-ddl', 'actCopyName=copy-name', 'actAbout=about');

{ Aplica os ícones e prepara as dicas dos botões que não têm texto. }
procedure SetActionIcons(aList: TActionList);
var
  Entry: String;
  i: Integer;
begin
  aList.Images := Icons;
  for i := 0 to aList.ActionCount - 1 do
    for Entry in ACTION_ICONS do
      if Copy(Entry, 1, Pos('=', Entry) - 1) = aList.Actions[i].Name then
        TAction(aList.Actions[i]).ImageIndex := IconIndex(Copy(Entry, Pos('=', Entry) + 1, MaxInt));
end;

{ Com ícone, a marca que o Windows desenha no menu quase não aparece. }
procedure SetToggle(aAction: TAction; aChecked: Boolean);
var
  Entry: String;
begin
  aAction.Checked := aChecked;
  if aChecked then
    aAction.ImageIndex := IconIndex('ok')
  else
    for Entry in ACTION_ICONS do
      if Copy(Entry, 1, Pos('=', Entry) - 1) = aAction.Name then
        aAction.ImageIndex := IconIndex(Copy(Entry, Pos('=', Entry) + 1, MaxInt));
end;

{ TfrmMain }

procedure TfrmMain.FormCreate(Sender: TObject);
begin
  Caption := 'ExSQL ' + {$IFDEF CPUAARCH64}'ARM64'{$ELSE}{$IFDEF CPU64}'x64'{$ELSE}'x86'{$ENDIF}{$ENDIF};
  GlobalConnManager := TConnectionManager.Create(@MetadataChanged);
  FConnectionErrors := TStringList.Create;
  FScriptErrors := TStringList.Create;
  FSettings := TSettings.Create;
  FSettings.Load(SettingsFile);
  FExportOptions := DefaultExportOptions;
  LoadWindowLayout;
  SetActionIcons(aclMain);
  mmnMain.Images := Icons;
  pmnTree.Images := Icons;
  pmnExecute.Images := Icons;
  tbrMain.Images := Icons;
  tbrTree.Images := Icons;
  tvwConnection.Images := Icons;
  { O texto dos nós viria preto do tema do Windows. }
  if DarkTheme then tvwConnection.Options := tvwConnection.Options - [tvoThemedDraw];
  pgcEditors.Images := Icons;

  FKeywords := TStringList.Create;
  FKeywords.Assign(cmpSQL.ItemList);
  tvwConnection.OnCustomDrawItem := @DrawTreeItem;
  tvwConnection.OnDeletion := @TreeDeletion;
  cmpSQL.OnExecute := @CompletionExecute;
  cmpSQL.OnSearchPosition := @CompletionSearch;

  FDefaultShortCuts := TStringList.Create;
  FDefaultShortCuts.AddStrings(DEFAULT_SHORTCUTS);
  ApplyShortCuts;

  dlgOpen.Options := dlgOpen.Options + [ofFileMustExist];
  dlgSave.Options := dlgSave.Options + [ofOverwritePrompt, ofPathMustExist];

  FFindDialog := TFindDialog.Create(Self);
  FFindDialog.OnFind := @FindDialogFind;
  FReplaceDialog := TReplaceDialog.Create(Self);
  FReplaceDialog.OnFind := @FindDialogFind;
  FReplaceDialog.OnReplace := @ReplaceDialogReplace;

  try
    FRecovery := TRecoveryStore.Create(RecoveryDir);
  except
    { Sem a cópia de segurança o editor ainda pode ser usado. }
    on E: Exception do LogError('Recuperação de documentos indisponível: ' + E.Message);
  end;
  FRecoveryTimer := TTimer.Create(Self);
  FRecoveryTimer.Interval := 10000;
  FRecoveryTimer.OnTimer := @RecoveryTick;
  ApplyPanels;
  UpdateActions;
end;

procedure TfrmMain.CreateWnd;
begin
  inherited CreateWnd;
  ApplyThemeToMenuBar(Handle);
  KeepMenuBarItems(Handle);
end;

procedure TfrmMain.FormDestroy(Sender: TObject);
var
  Limit: QWord;
begin
  Application.RemoveAsyncCalls(Self);
  while pgcEditors.PageCount > 0 do
    pgcEditors.Pages[0].Free;
  FreeAndNil(GlobalConnManager);
  { Uma thread presa em uma conexão lenta não deve segurar o encerramento. }
  Limit := GetTickCount64 + 2000;
  while (RunningMetadataServices > 0) and (GetTickCount64 < Limit) do
    CheckSynchronize(10);
  ClearConnections;
  FRecovery.Free;
  FKeywords.Free;
  FDefaultShortCuts.Free;
  FSettings.Free;
  FConnectionErrors.Free;
  FScriptErrors.Free;
end;

procedure TfrmMain.FormClose(Sender: TObject; var CloseAction: TCloseAction);
begin
  SaveWindowLayout;
end;

procedure TfrmMain.FormCloseQuery(Sender: TObject; var CanClose: Boolean);
var
  i: Integer;
  Pending, Unsaved: String;
begin
  CanClose := False;
  Unsaved := '';
  for i := 0 to pgcEditors.PageCount - 1 do
  begin
    if Tabs[i].Running then
    begin
      ShowWarning('Há uma consulta em execução em "' + Tabs[i].Caption + '". Cancele-a antes de fechar o ExSQL.');
      Exit;
    end;
    if Tabs[i].Modified then
      Unsaved := Unsaved + LineEnding + '- ' + Tabs[i].Caption;
  end;

  Pending := PendingTabs(0);
  if (Pending <> '') and not Confirm('Há alterações não confirmadas em:' + Pending + LineEnding + LineEnding +
    'Deseja descartá-las e fechar mesmo assim?') then Exit;

  if Unsaved <> '' then
    case AskToSave('Há documentos não salvos:' + Unsaved + LineEnding + LineEnding + 'Deseja salvá-los antes de fechar?') of
      mrYes:
        for i := 0 to pgcEditors.PageCount - 1 do
          if Tabs[i].Modified and not SaveTab(Tabs[i], False) then Exit;
      mrNo: ;
      else Exit;
    end;
  CanClose := True;
end;

{ Árvore de conexões }

function TfrmMain.ConnectionNode(aNode: TTreeNode): TTreeNode;
begin
  Result := aNode;
  while Assigned(Result) and not (TObject(Result.Data) is TConnectionInfo) do
    Result := Result.Parent;
end;

function TfrmMain.SelectedInfo: TConnectionInfo;
var
  Node: TTreeNode;
begin
  Result := nil;
  Node := ConnectionNode(tvwConnection.Selected);
  if Assigned(Node) then
    Result := TConnectionInfo(Node.Data);
end;

function TfrmMain.FindConnectionNode(aCodConn: Integer): TTreeNode;
var
  i: Integer;
begin
  for i := 0 to tvwConnection.Items.Count - 1 do
  begin
    Result := tvwConnection.Items[i];
    if (TObject(Result.Data) is TConnectionInfo) and (TConnectionInfo(Result.Data).aCodConn = aCodConn) then Exit;
  end;
  Result := nil;
end;

function TfrmMain.FindInfo(aCodConn: Integer): TConnectionInfo;
var
  Node: TTreeNode;
begin
  Result := nil;
  Node := FindConnectionNode(aCodConn);
  if Assigned(Node) then
    Result := TConnectionInfo(Node.Data);
end;

procedure TfrmMain.LoadConnections;
var
  Infos: TObjectList;
  Info: TConnectionInfo;
  Service: TMetadataService;
  Node, Group: TTreeNode;
  i, Selected: Integer;
  Content: String;

  function GroupNode(const aName: String): TTreeNode;
  begin
    if aName = '' then Exit(nil);
    Result := tvwConnection.Items.GetFirstNode;
    while Assigned(Result) do
    begin
      if not Assigned(Result.Data) and SameText(Result.Text, aName) then Exit;
      Result := Result.GetNextSibling;
    end;
    Result := tvwConnection.Items.Add(nil, aName);
    Result.ImageIndex := IconIndex('group');
    Result.SelectedIndex := Result.ImageIndex;
  end;

begin
  Selected := 0;
  if Assigned(SelectedInfo) then Selected := SelectedInfo.aCodConn;
  tvwConnection.BeginUpdate;
  try
    ClearConnections;
    try
      Infos := LoadConnectionInfos;
      try
        for i := 0 to Infos.Count - 1 do
        begin
          Info := TConnectionInfo(Infos[i]);
          Group := GroupNode(Info.aGroup);
          Content := Info.aName;
          if Info.aFavorite then Content := FAVORITE_MARK + Content;
          Node := tvwConnection.Items.AddChild(Group, Content);
          Node.Data := Info;
          if Assigned(Group) then Group.Expanded := True;
          { As conexões abertas continuam como estavam. }
          Service := GlobalConnManager.Find(Info.aCodConn);
          if Assigned(Service) and (Service.State = msConnected) then
            FillExplorer(Node, Service);
        end;
      finally
        Infos.Free;
      end;
    except
      on E: Exception do
        ShowError('Ocorreu um erro ao tentar obter as conexões configuradas. "' + E.Message + '"');
    end;
    if Selected <> 0 then
      tvwConnection.Selected := FindConnectionNode(Selected);
  finally
    tvwConnection.EndUpdate;
  end;
  UpdateActions;
end;

procedure TfrmMain.ClearConnections;
var
  i: Integer;
begin
  for i := 0 to tvwConnection.Items.Count - 1 do
  begin
    TObject(tvwConnection.Items[i].Data).Free;
    tvwConnection.Items[i].Data := nil;
  end;
  tvwConnection.Items.Clear;
end;

{ Negrito para conexões abertas e itálico enquanto conectam. }
procedure TfrmMain.DrawTreeItem(Sender: TCustomTreeView; Node: TTreeNode; State: TCustomDrawState;
  var DefaultDraw: Boolean);
var
  Service: TMetadataService;
begin
  DefaultDraw := True;
  Sender.Canvas.Font.Style := [];
  if not (TObject(Node.Data) is TConnectionInfo) or not Assigned(GlobalConnManager) then Exit;
  Service := GlobalConnManager.Find(TConnectionInfo(Node.Data).aCodConn);
  if not Assigned(Service) then Exit;
  if Service.State = msConnected then
    Sender.Canvas.Font.Style := [fsBold]
  else
    Sender.Canvas.Font.Style := [fsItalic];
end;

procedure TfrmMain.TreeDeletion(Sender: TObject; Node: TTreeNode);
begin
  TObject(Node.Data).Free;
  Node.Data := nil;
end;

procedure TfrmMain.tvwConnectionExpanding(Sender: TObject; Node: TTreeNode; var AllowExpansion: Boolean);
var
  Service: TMetadataService;
begin
  AllowExpansion := True;
  if not Assigned(ConnectionNode(Node)) then Exit;
  Service := GlobalConnManager.Find(TConnectionInfo(ConnectionNode(Node).Data).aCodConn);
  if Assigned(Service) then
    PrepareNode(Node, Service);
end;

procedure TfrmMain.MetadataChanged(aService: TMetadataService; const aKey: String);
var
  Node: TTreeNode;
  Unused: Integer;
begin
  Node := FindConnectionNode(aService.Info.aCodConn);

  if aService.State = msFailed then
  begin
    LogError('Falha na conexão ' + aService.Info.aName + ': ' + aService.ErrorMessage);
    FConnectionErrors.Add(aService.Info.aName + ': ' + Trim(aService.ErrorMessage));
    GlobalConnManager.Disconnect(aService.Info.aCodConn);
    if Assigned(Node) then Node.DeleteChildren;
    { O diálogo não pode segurar a thread que chamou este evento. }
    Application.QueueAsyncCall(@ShowConnectionErrors, 0);
    UpdateActions;
    Exit;
  end;

  if Assigned(Node) then
    if aKey = '' then
    begin
      aService.OnScript := @ScriptReady;
      FillExplorer(Node, aService);
      Node.Expand(False);
    end
    else
      ListArrived(Node, aService, aKey);

  if cmpSQL.IsActive and Assigned(ActiveTab) and (ActiveTab.Info.aCodConn = aService.Info.aCodConn) then
  begin
    Unused := 0;
    CompletionSearch(Unused);
  end
  else if FCompletionWaiting and (aKey <> '') then
  begin
    FCompletionWaiting := False;
    tmrCompletionTimer(nil);
  end;
  UpdateActions;
end;

procedure TfrmMain.ShowConnectionErrors(Data: PtrInt);
var
  Content: String;
begin
  if FScriptErrors.Count > 0 then
  begin
    Content := Trim(FScriptErrors.Text);
    FScriptErrors.Clear;
    ShowError('Não foi possível gerar o script.' + LineEnding + LineEnding + Content);
  end;
  if FConnectionErrors.Count = 0 then Exit;
  Content := Trim(FConnectionErrors.Text);
  FConnectionErrors.Clear;
  ShowError('Não foi possível manter a conexão.' + LineEnding + LineEnding + Content);
end;

procedure TfrmMain.OpenConnection(aInfo: TConnectionInfo);
var
  i: Integer;
begin
  GlobalConnManager.Connect(aInfo);
  for i := 0 to pgcEditors.PageCount - 1 do
    if (Tabs[i].Info.aCodConn = aInfo.aCodConn) and Tabs[i].Suspended then
      Tabs[i].Reconnect(aInfo);
  UpdateActions;
end;

procedure TfrmMain.DropConnection(aCodConn: Integer);
var
  Node: TTreeNode;
  i: Integer;
begin
  for i := 0 to pgcEditors.PageCount - 1 do
    if Tabs[i].Info.aCodConn = aCodConn then
      Tabs[i].Suspend;
  GlobalConnManager.Disconnect(aCodConn);
  Node := FindConnectionNode(aCodConn);
  if Assigned(Node) then
  begin
    Node.DeleteChildren;
  end;
  UpdateActions;
end;

function TfrmMain.PendingTabs(aCodConn: Integer): String;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to pgcEditors.PageCount - 1 do
    if ((aCodConn = 0) or (Tabs[i].Info.aCodConn = aCodConn)) and Tabs[i].HasPendingWork then
      Result := Result + LineEnding + '- ' + Tabs[i].Caption;
end;

function TfrmMain.CanDropConnection(aCodConn: Integer): Boolean;
var
  i: Integer;
  Pending: String;
begin
  for i := 0 to pgcEditors.PageCount - 1 do
    if (Tabs[i].Info.aCodConn = aCodConn) and Tabs[i].Running then
    begin
      ShowWarning('Há uma consulta em execução nesta conexão. Cancele-a antes de continuar.');
      Exit(False);
    end;
  Pending := PendingTabs(aCodConn);
  Result := (Pending = '') or Confirm('Há alterações não confirmadas em:' + Pending + LineEnding + LineEnding +
    'Deseja descartá-las e continuar?');
end;

procedure TfrmMain.tvwConnectionDblClick(Sender: TObject);
var
  Info: TConnectionInfo;
begin
  if not Assigned(tvwConnection.Selected) or not (TObject(tvwConnection.Selected.Data) is TConnectionInfo) then Exit;
  Info := SelectedInfo;
  if not Assigned(GlobalConnManager.Find(Info.aCodConn)) then
    OpenConnection(Info);
end;

procedure TfrmMain.tvwConnectionSelectionChanged(Sender: TObject);
begin
  UpdateActions;
end;

procedure TfrmMain.actConnectExecute(Sender: TObject);
begin
  if Assigned(SelectedInfo) then
    OpenConnection(SelectedInfo);
end;

procedure TfrmMain.actDisconnectExecute(Sender: TObject);
begin
  if Assigned(SelectedInfo) and CanDropConnection(SelectedInfo.aCodConn) then
    DropConnection(SelectedInfo.aCodConn);
end;

procedure TfrmMain.actReconnectExecute(Sender: TObject);
var
  Info: TConnectionInfo;
begin
  Info := SelectedInfo;
  if not Assigned(Info) or not CanDropConnection(Info.aCodConn) then Exit;
  DropConnection(Info.aCodConn);
  OpenConnection(Info);
end;

function TfrmMain.SelectedService: TMetadataService;
begin
  Result := nil;
  if Assigned(SelectedInfo) then
    Result := GlobalConnManager.Find(SelectedInfo.aCodConn);
end;

procedure TfrmMain.actRefreshExecute(Sender: TObject);
begin
  if Assigned(SelectedService) and not RefreshNode(tvwConnection.Selected, SelectedService) then
    SelectedService.Refresh;
end;

procedure TfrmMain.RequestScript(aScript: TScriptKind);
var
  Item: TCatalogItem;
begin
  Item := NodeItem(tvwConnection.Selected);
  if Assigned(SelectedService) and CanScript(SelectedInfo.DBType, Item, aScript) then
    SelectedService.RequestScript(Item, aScript);
end;

procedure TfrmMain.actGenerateSelectExecute(Sender: TObject);
begin
  RequestScript(skSelect);
end;

procedure TfrmMain.actGenerateInsertExecute(Sender: TObject);
begin
  RequestScript(skInsert);
end;

procedure TfrmMain.actGenerateUpdateExecute(Sender: TObject);
begin
  RequestScript(skUpdate);
end;

procedure TfrmMain.actGenerateDeleteExecute(Sender: TObject);
begin
  RequestScript(skDelete);
end;

procedure TfrmMain.actOpenTableExecute(Sender: TObject);
begin
  RequestScript(skOpen);
end;

procedure TfrmMain.actCopyDDLExecute(Sender: TObject);
begin
  RequestScript(skCopyDDL);
end;

procedure TfrmMain.actGetDDLExecute(Sender: TObject);
begin
  RequestScript(skDDL);
end;

procedure TfrmMain.actCopyNameExecute(Sender: TObject);
var
  Item: TCatalogItem;
begin
  Item := NodeItem(tvwConnection.Selected);
  if not Assigned(Item) or not Assigned(SelectedService) then Exit;
  if Item.Kind in [ckTable..ckSynonym] then
    Clipboard.AsText := QualifiedName(SelectedInfo.DBType, Item.Schema, Item.Name, SelectedService.DefaultSchema)
  else
    Clipboard.AsText := Item.Name;
end;

procedure TfrmMain.ScriptReady(aService: TMetadataService; aScript: TScriptKind; const aText, aError: String);
var
  Info: TConnectionInfo;
begin
  if aError <> '' then
  begin
    FScriptErrors.Add(aService.Info.aName + ': ' + Trim(aError));
    Application.QueueAsyncCall(@ShowConnectionErrors, 0);
    Exit;
  end;
  if aScript = skCopyDDL then
  begin
    Clipboard.AsText := aText;
    Exit;
  end;
  Info := FindInfo(aService.Info.aCodConn);
  if not Assigned(Info) then Exit;
  OpenQuery(Info, aText);
  if aScript = skOpen then actExecuteSQLExecute(nil);
end;

procedure TfrmMain.actFavoriteExecute(Sender: TObject);
begin
  if not Assigned(SelectedInfo) then Exit;
  try
    SetConnectionFavorite(SelectedInfo.aCodConn, not SelectedInfo.aFavorite);
  except
    on E: Exception do ShowError('Não foi possível alterar a conexão: ' + E.Message);
  end;
  LoadConnections;
end;

procedure ListGroups(aTree: TTreeView; aList: TStrings);
var
  Node: TTreeNode;
begin
  Node := aTree.Items.GetFirstNode;
  while Assigned(Node) do
  begin
    if not Assigned(Node.Data) then aList.Add(Node.Text);
    Node := Node.GetNextSibling;
  end;
end;

procedure TfrmMain.actNewConnExecute(Sender: TObject);
var
  Groups: TStringList;
begin
  Groups := TStringList.Create;
  try
    ListGroups(tvwConnection, Groups);
    if frmCreateConn.EditConnection(nil, Groups) then
      LoadConnections;
  finally
    Groups.Free;
  end;
end;

procedure TfrmMain.actEditConnExecute(Sender: TObject);
var
  Info: TConnectionInfo;
  Groups: TStringList;
  Code, i: Integer;
  WasOpen: Boolean;
begin
  Info := SelectedInfo;
  { As sessões abertas usam os dados antigos e serão refeitas ao salvar. }
  if not Assigned(Info) or not CanDropConnection(Info.aCodConn) then Exit;
  Code := Info.aCodConn;
  WasOpen := Assigned(GlobalConnManager.Find(Code));
  Groups := TStringList.Create;
  try
    ListGroups(tvwConnection, Groups);
    if not frmCreateConn.EditConnection(Info, Groups) then Exit;
  finally
    Groups.Free;
  end;

  DropConnection(Code);
  LoadConnections;
  Info := FindInfo(Code);
  if not Assigned(Info) then Exit;
  if WasOpen then
    OpenConnection(Info)
  else
    { Atualiza as abas, que continuam sem conexão. }
    for i := 0 to pgcEditors.PageCount - 1 do
      if Tabs[i].Info.aCodConn = Code then
      begin
        Tabs[i].Reconnect(Info);
        Tabs[i].Suspend;
      end;
end;

procedure TfrmMain.actDeleteConnExecute(Sender: TObject);
var
  Info: TConnectionInfo;
begin
  Info := SelectedInfo;
  if not Assigned(Info) then Exit;
  if not Confirm('Deseja realmente excluir a conexão "' + Info.aName + '"?', 'Excluir') then Exit;
  if not CanDropConnection(Info.aCodConn) then Exit;
  DropConnection(Info.aCodConn);
  try
    DeleteConnection(Info.aCodConn);
  except
    on E: Exception do
      ShowError('Ocorreu um erro ao excluir a conexão "' + E.Message + '".');
  end;
  LoadConnections;
end;

procedure TfrmMain.actCopyConnExecute(Sender: TObject);
var
  Info: TConnectionInfo;
  NewName: String;
begin
  if not Assigned(SelectedInfo) then Exit;
  NewName := SelectedInfo.aName + ' - cópia';
  if not AskText('Nome da nova conexão:', NewName) then Exit;
  if Trim(NewName) = '' then
  begin
    ShowWarning('Informe um nome válido para a conexão.');
    Exit;
  end;
  { A senha já está protegida em aPassword e é copiada como está. }
  Info := SelectedInfo.Clone;
  try
    Info.aName := Trim(NewName);
    try
      InsertConnection(Info);
    except
      on E: Exception do
        ShowError('Ocorreu um erro ao copiar a conexão "' + E.Message + '".');
    end;
  finally
    Info.Free;
  end;
  LoadConnections;
end;

{ Abas }

function TfrmMain.GetTab(aIndex: Integer): TEditorTab;
begin
  Result := pgcEditors.Pages[aIndex] as TEditorTab;
end;

function TfrmMain.ActiveTab: TEditorTab;
begin
  Result := nil;
  if pgcEditors.ActivePage is TEditorTab then
    Result := TEditorTab(pgcEditors.ActivePage);
end;

function TfrmMain.NewTab(aInfo: TConnectionInfo): TEditorTab;
begin
  Result := TEditorTab.CreateTab(pgcEditors, aInfo, FSettings);
  if Assigned(FRecovery) then Result.RecoveryId := FRecovery.NewId;
  Result.OnStateChanged := @TabStateChanged;
  Result.OnExecuted := @TabExecuted;
  Result.Editor.OnKeyPress := @EditorKeyPress;
  cmpSQL.AddEditor(Result.Editor);
  pgcEditors.ActivePage := Result;
  if Result.Editor.CanFocus then Result.Editor.SetFocus;
  UpdateActions;
end;

function TfrmMain.OpenQuery(aInfo: TConnectionInfo; const aSQL: String): TEditorTab;
begin
  if not Assigned(GlobalConnManager.Find(aInfo.aCodConn)) then
    OpenConnection(aInfo);
  Result := NewTab(aInfo);
  Result.Editor.Text := aSQL;
  Result.Editor.Modified := False;
  Result.Editor.ClearUndo;
end;

procedure TfrmMain.actEditSQLExecute(Sender: TObject);
begin
  if not Assigned(SelectedInfo) then Exit;
  if not Assigned(GlobalConnManager.Find(SelectedInfo.aCodConn)) then
    OpenConnection(SelectedInfo);
  NewTab(SelectedInfo);
end;

procedure TfrmMain.actNewExecute(Sender: TObject);
var
  Info: TConnectionInfo;
begin
  Info := nil;
  if Assigned(ActiveTab) then
    Info := FindInfo(ActiveTab.Info.aCodConn);
  if not Assigned(Info) then
    Info := SelectedInfo;
  if not Assigned(Info) then
  begin
    ShowWarning('Selecione uma conexão para abrir o editor.');
    Exit;
  end;
  if not Assigned(GlobalConnManager.Find(Info.aCodConn)) then
    OpenConnection(Info);
  NewTab(Info);
end;

function TfrmMain.CanCloseTab(aTab: TEditorTab): Boolean;
begin
  Result := False;
  if aTab.Running then
  begin
    ShowWarning('Esta aba tem uma consulta em execução. Cancele-a antes de fechar a aba.');
    Exit;
  end;
  if aTab.HasPendingWork and
     not Confirm('Há alterações não confirmadas nesta aba. Deseja descartá-las e fechar mesmo assim?') then Exit;
  if aTab.Modified then
    case AskToSave('O texto desta aba não foi salvo. Deseja salvá-lo antes de fechar?') of
      mrYes: if not SaveTab(aTab, False) then Exit;
      mrNo: ;
      else Exit;
    end;
  Result := True;
end;

procedure TfrmMain.actCloseExecute(Sender: TObject);
var
  Tab: TEditorTab;
begin
  Tab := ActiveTab;
  if not Assigned(Tab) or not CanCloseTab(Tab) then Exit;
  if Assigned(FRecovery) then FRecovery.Discard(Tab.RecoveryId);
  cmpSQL.RemoveEditor(Tab.Editor);
  Tab.Free;
  DropPendingResize;
  UpdateActions;
end;

procedure TfrmMain.pgcEditorsChange(Sender: TObject);
begin
  { Tamanhos ajustados em outra aba. }
  if Assigned(ActiveTab) then ActiveTab.ApplyPanels;
  UpdateActions;
end;

procedure TfrmMain.TabStateChanged(Sender: TObject);
begin
  UpdateActions;
end;

procedure TfrmMain.TabExecuted(Sender: TObject);
begin
  if FSettings.KeepHistory then AddHistoryEntry(TEditorTab(Sender).LastEntry);
end;

{ O ícone de cada conexão mostra se ela está fechada, conectando ou aberta. }
procedure TfrmMain.UpdateConnectionIcons;

  procedure Update(aNode: TTreeNode);
  var
    Service: TMetadataService;
    IconName: String;
  begin
    while Assigned(aNode) do
    begin
      if TObject(aNode.Data) is TConnectionInfo then
      begin
        Service := GlobalConnManager.Find(TConnectionInfo(aNode.Data).aCodConn);
        if not Assigned(Service) then
          IconName := 'connection'
        else if Service.State = msConnected then
          IconName := 'connected'
        else
          IconName := 'connecting';
        aNode.ImageIndex := IconIndex(IconName);
        aNode.SelectedIndex := aNode.ImageIndex;
      end
      else
        Update(aNode.GetFirstChild);
      aNode := aNode.GetNextSibling;
    end;
  end;

begin
  Update(tvwConnection.Items.GetFirstNode);
  tvwConnection.Invalidate;
end;

procedure TfrmMain.UpdateActions;
var
  Info: TConnectionInfo;
  Service: TMetadataService;
  Tab: TEditorTab;
  Item: TCatalogItem;
  HasTab, Idle, Any: Boolean;
  i: Integer;
begin
  if (csDestroying in ComponentState) or not Assigned(GlobalConnManager) then Exit;
  UpdateConnectionIcons;
  Info := SelectedInfo;
  Service := nil;
  if Assigned(Info) then Service := GlobalConnManager.Find(Info.aCodConn);
  actConnect.Enabled := Assigned(Info) and not Assigned(Service);
  actDisconnect.Enabled := Assigned(Service);
  actReconnect.Enabled := Assigned(Service);
  actRefresh.Enabled := Assigned(Service) and (Service.State = msConnected);
  actEditSQL.Enabled := Assigned(Info);
  actEditConn.Enabled := Assigned(Info);
  actDeleteConn.Enabled := Assigned(Info);
  actCopyConn.Enabled := Assigned(Info);
  actFavorite.Enabled := Assigned(Info);
  SetToggle(actFavorite, Assigned(Info) and Info.aFavorite);

  Item := NodeItem(tvwConnection.Selected);
  Any := actRefresh.Enabled and Assigned(Item);
  actGenerateSelect.Enabled := Any and CanScript(Info.DBType, Item, skSelect);
  actGetDDL.Enabled := Any and CanScript(Info.DBType, Item, skDDL);
  actGenerateInsert.Enabled := Any and CanScript(Info.DBType, Item, skInsert);
  actGenerateUpdate.Enabled := actGenerateInsert.Enabled;
  actGenerateDelete.Enabled := actGenerateInsert.Enabled;
  actOpenTable.Enabled := actGenerateSelect.Enabled;
  actCopyDDL.Enabled := actGetDDL.Enabled;
  actCopyName.Enabled := Any;

  Tab := ActiveTab;
  HasTab := Assigned(Tab);
  Idle := HasTab and not Tab.Running;
  actExecuteSQL.Enabled := Idle;
  actExecuteCurrent.Enabled := Idle;
  actScriptExecute.Enabled := Idle;
  actCancelExecution.Enabled := HasTab and Tab.CanAbandon;
  if HasTab and Tab.MustAbandon then
    actCancelExecution.Caption := 'Abandonar'
  else
    actCancelExecution.Caption := 'Cance&lar';
  actCommit.Enabled := HasTab and Tab.HasPendingWork;
  actRollback.Enabled := actCommit.Enabled;
  actAutoCommit.Enabled := Idle;
  SetToggle(actAutoCommit, HasTab and Tab.AutoCommit);
  actSave.Enabled := HasTab;
  actSaveAs.Enabled := HasTab;
  actClose.Enabled := HasTab;
  actFind.Enabled := HasTab;
  actReplace.Enabled := HasTab;
  actFindNext.Enabled := HasTab;
  actFindPrevious.Enabled := HasTab;
  actGoToLine.Enabled := HasTab;
  actToggleComment.Enabled := HasTab;
  actIndent.Enabled := HasTab;
  actUnindent.Enabled := HasTab;
  actFormatSQL.Enabled := HasTab;
  actSaveQuery.Enabled := HasTab;
  actExport.Enabled := Idle and Assigned(Tab.ActiveResult);

  Any := False;
  for i := 0 to pgcEditors.PageCount - 1 do
    if Tabs[i].Running then Any := True;
  tmrExecution.Enabled := Any;
  UpdateStatus;
end;

procedure TfrmMain.UpdateStatus;
var
  Tab: TEditorTab;
  Content: String;
begin
  Tab := ActiveTab;
  Content := '';
  if Assigned(Tab) and Tab.CanAbandon and Tab.MustAbandon then
    Content := 'Aguardando o banco... ' + FormatDateTime('hh:nn:ss', Tab.ElapsedNs / 86400e9)
  else if Assigned(Tab) and Tab.Running then
    Content := 'Executando... ' + FormatDateTime('hh:nn:ss', Tab.ElapsedNs / 86400e9)
  else if Assigned(Tab) then
    Content := 'Pronto';
  stbMain.Panels[0].Text := Content;

  Content := '';
  if Assigned(Tab) then
  begin
    Content := Tab.Info.aName;
    if Tab.Suspended then Content := Content + ' | Desconectada';
    if Tab.AutoCommit then Content := Content + ' | Autocommit';
    if Tab.HasPendingWork then Content := Content + ' | Alterações não confirmadas';
  end;
  stbMain.Panels[1].Text := Content;
end;

procedure TfrmMain.stbMainDrawPanel(StatusBar: TStatusBar; Panel: TStatusPanel; const Rect: TRect);
var
  Tab: TEditorTab;
  Service: TMetadataService;
  IconName: String;
  Style: TTextStyle;
  Size: Integer;
begin
  Tab := ActiveTab;
  StatusBar.Canvas.Brush.Color := clBtnFace;
  StatusBar.Canvas.FillRect(Rect);
  if not Assigned(Tab) then Exit;

  if Panel.Index = 0 then
  begin
    IconName := 'idle';
    if Tab.Running then IconName := 'loading';
  end
  else
  begin
    Service := GlobalConnManager.Find(Tab.Info.aCodConn);
    if Tab.Suspended or not Assigned(Service) then
      IconName := 'disconnect'
    else if Tab.HasPendingWork then
      IconName := 'pending'
    else if Service.State = msConnected then
      IconName := 'connected'
    else
      IconName := 'connecting';
  end;
  Size := Scale96ToForm(16);
  Icons.DrawForControl(StatusBar.Canvas, Rect.Left + 4, (Rect.Top + Rect.Bottom - Size) div 2, IconIndex(IconName), 16, StatusBar);
  Style := StatusBar.Canvas.TextStyle;
  Style.Layout := tlCenter;
  Style.SingleLine := True;
  StatusBar.Canvas.Font.Color := clBtnText;
  StatusBar.Canvas.TextRect(Rect, Rect.Left + Size + 9, Rect.Top, Panel.Text, Style);
end;

{ Painéis }

procedure TfrmMain.ApplyPanels;
var
  i: Integer;
begin
  SetToggle(actShowExplorer, pnlExplorer.Visible);
  splExplorer.Visible := pnlExplorer.Visible;
  splExplorer.Left := pnlExplorer.Width;
  SetToggle(actShowMessages, FSettings.ShowMessages);
  SetToggle(actResultsBeside, FSettings.ResultsBeside);
  for i := 0 to pgcEditors.PageCount - 1 do Tabs[i].ApplyPanels;
end;

procedure TfrmMain.actShowExplorerExecute(Sender: TObject);
begin
  pnlExplorer.Visible := not pnlExplorer.Visible;
  ApplyPanels;
end;

procedure TfrmMain.actShowMessagesExecute(Sender: TObject);
begin
  FSettings.ShowMessages := not FSettings.ShowMessages;
  ApplyPanels;
end;

procedure TfrmMain.actResultsBesideExecute(Sender: TObject);
begin
  FSettings.ResultsBeside := not FSettings.ResultsBeside;
  ApplyPanels;
end;

procedure TfrmMain.tmrExecutionTimer(Sender: TObject);
begin
  UpdateStatus;
end;

{ Execução }

procedure TfrmMain.ExecuteActive(aScope: TExecScope);
var
  Tab: TEditorTab;
  Info: TConnectionInfo;
begin
  Tab := ActiveTab;
  if not Assigned(Tab) or Tab.Running then Exit;
  if Tab.Suspended then
  begin
    Info := FindInfo(Tab.Info.aCodConn);
    if not Assigned(Info) then
    begin
      ShowWarning('A conexão desta aba não existe mais. Copie o texto para uma aba de outra conexão.');
      Exit;
    end;
    if not Confirm('A conexão com o banco de dados está fechada. Deseja reconectar?', 'Reconectar') then Exit;
    OpenConnection(Info);
  end;
  try
    Tab.ExecuteText(aScope);
  except
    on E: Exception do ShowWarning(E.Message);
  end;
end;

procedure TfrmMain.actExecuteSQLExecute(Sender: TObject);
begin
  ExecuteActive(esSelection);
end;

procedure TfrmMain.actExecuteCurrentExecute(Sender: TObject);
begin
  ExecuteActive(esStatement);
end;

procedure TfrmMain.actScriptExecuteExecute(Sender: TObject);
begin
  ExecuteActive(esAll);
end;

procedure TfrmMain.actCancelExecutionExecute(Sender: TObject);
var
  Tab: TEditorTab;
begin
  Tab := ActiveTab;
  if not Assigned(Tab) or not Tab.Running then Exit;
  if not Tab.MustAbandon then
  begin
    Tab.Cancel;
    Exit;
  end;
  if Confirm('O banco não interrompeu o comando ou o driver não oferece cancelamento.' + LineEnding + LineEnding +
    'Abandonar libera a aba com uma nova conexão. O comando pode continuar no banco até terminar, e as alterações ' +
    'pendentes desta aba serão desfeitas.', 'Abandonar') then
    Tab.Abandon;
end;

procedure TfrmMain.actCommitExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) or not ActiveTab.HasPendingWork then Exit;
  if not Confirm('Deseja aplicar as alterações feitas?', 'Commit') then Exit;
  try
    ActiveTab.Commit;
  except
    on E: Exception do ShowError('Não foi possível aplicar as alterações: ' + E.Message);
  end;
end;

procedure TfrmMain.actRollbackExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) or not ActiveTab.HasPendingWork then Exit;
  if not Confirm('Deseja desfazer as alterações feitas?', 'Rollback') then Exit;
  try
    ActiveTab.Rollback;
  except
    on E: Exception do ShowError('Não foi possível desfazer as alterações: ' + E.Message);
  end;
end;

procedure TfrmMain.actAutoCommitExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) then Exit;
  try
    ActiveTab.AutoCommit := not ActiveTab.AutoCommit;
  except
    on E: Exception do ShowWarning(E.Message);
  end;
  UpdateActions;
end;

{ Documentos }

procedure TfrmMain.OpenDocument(const aFileName: String);
var
  Tab: TEditorTab;
  i: Integer;
begin
  for i := 0 to pgcEditors.PageCount - 1 do
    if SameFileName(Tabs[i].FileName, aFileName) then
    begin
      pgcEditors.ActivePage := Tabs[i];
      UpdateActions;
      Exit;
    end;
  Tab := ActiveTab;
  { Só reaproveita uma aba vazia: abrir nunca descarta texto. }
  if (Tab.FileName <> '') or (Trim(Tab.Editor.Text) <> '') or Tab.Running then
    Tab := NewTab(Tab.Info);
  try
    Tab.LoadFromFile(aFileName);
  except
    on E: Exception do ShowError('Não foi possível abrir "' + aFileName + '": ' + E.Message);
  end;
end;

procedure TfrmMain.actOpenExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) then actNewExecute(Sender);
  if Assigned(ActiveTab) and dlgOpen.Execute then
    OpenDocument(dlgOpen.FileName);
end;

function TfrmMain.SaveTab(aTab: TEditorTab; aAskName: Boolean): Boolean;
var
  Target: String;
begin
  Result := False;
  Target := aTab.FileName;
  if aAskName or (Target = '') then
  begin
    pgcEditors.ActivePage := aTab;
    dlgSave.FileName := Target;
    if not dlgSave.Execute then Exit;
    Target := dlgSave.FileName;
  end;
  try
    aTab.SaveToFile(Target);
    if Assigned(FRecovery) then FRecovery.Discard(aTab.RecoveryId);
    Result := True;
  except
    on E: Exception do ShowError('Não foi possível salvar "' + Target + '": ' + E.Message);
  end;
end;

procedure TfrmMain.actSaveExecute(Sender: TObject);
begin
  if Assigned(ActiveTab) then SaveTab(ActiveTab, False);
end;

procedure TfrmMain.actSaveAsExecute(Sender: TObject);
begin
  if Assigned(ActiveTab) then SaveTab(ActiveTab, True);
end;

procedure TfrmMain.RecoveryTick(Sender: TObject);
var
  i: Integer;
begin
  if not Assigned(FRecovery) then Exit;
  for i := 0 to pgcEditors.PageCount - 1 do
    if Tabs[i].NeedsBackup then
    begin
      Tabs[i].NeedsBackup := False;
      if Tabs[i].Modified then
        FRecovery.Store(Tabs[i].RecoveryId, Tabs[i].Info.aCodConn, Tabs[i].FileName, Tabs[i].Editor.Text)
      else
        FRecovery.Discard(Tabs[i].RecoveryId);
    end;
end;

procedure TfrmMain.RecoverDocuments;
var
  Documents: TObjectList;
  Item: TRecoveredDocument;
  Info, Missing: TConnectionInfo;
  Tab: TEditorTab;
  i: Integer;
begin
  if not Assigned(FRecovery) then Exit;
  try
    Documents := FRecovery.LoadOrphans;
  except
    on E: Exception do
    begin
      LogError('Falha ao ler documentos para recuperação: ' + E.Message);
      Exit;
    end;
  end;
  Missing := TConnectionInfo.Create;
  try
    Missing.aName := 'sem conexão';
    if Documents.Count > 0 then
    begin
      if ConfirmSafe(Format('O ExSQL foi encerrado de forma inesperada com %d documento(s) não salvo(s). ' +
        'Deseja recuperá-los?', [Documents.Count]), 'Recuperar', 'Descartar') then
      begin
        for i := 0 to Documents.Count - 1 do
        begin
          Item := TRecoveredDocument(Documents[i]);
          Info := FindInfo(Item.CodConn);
          if not Assigned(Info) then Info := Missing;
          Tab := NewTab(Info);
          Tab.Suspend;
          Tab.Recover(Item.FileName, Item.Text);
        end;
        { Garante a nova cópia antes de apagar a anterior. }
        RecoveryTick(nil);
      end;
    end;
    FRecovery.DiscardOrphans;
  finally
    Missing.Free;
    Documents.Free;
  end;
end;

{ Edição }

procedure TfrmMain.actUndoExecute(Sender: TObject);
begin
  if Assigned(ActiveTab) then ActiveTab.Editor.Undo;
end;

procedure TfrmMain.actRedoExecute(Sender: TObject);
begin
  if Assigned(ActiveTab) then ActiveTab.Editor.Redo;
end;

procedure TfrmMain.actCopyExecute(Sender: TObject);
begin
  if Assigned(ActiveTab) then ActiveTab.Editor.CopyToClipboard;
end;

procedure TfrmMain.actPasteExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) then Exit;
  ActiveTab.Selector.DiscardAutoSelection;
  ActiveTab.Editor.PasteFromClipboard;
end;

procedure TfrmMain.actCutExecute(Sender: TObject);
begin
  if Assigned(ActiveTab) then ActiveTab.Editor.CutToClipboard;
end;

procedure TfrmMain.actIndentExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) then Exit;
  ActiveTab.Selector.DiscardAutoSelection;
  ActiveTab.Editor.CommandProcessor(ecBlockIndent, '', nil);
end;

procedure TfrmMain.actUnindentExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) then Exit;
  ActiveTab.Selector.DiscardAutoSelection;
  ActiveTab.Editor.CommandProcessor(ecBlockUnindent, '', nil);
end;

procedure TfrmMain.actToggleCommentExecute(Sender: TObject);
var
  Editor: TSynEdit;
  First, Last, i: Integer;
  Content: String;
begin
  if not Assigned(ActiveTab) then Exit;
  ActiveTab.Selector.DiscardAutoSelection;
  Editor := ActiveTab.Editor;
  First := Editor.CaretY;
  Last := First;
  if Editor.SelAvail then
  begin
    First := Editor.BlockBegin.Y;
    Last := Editor.BlockEnd.Y;
    { Seleção que termina no início de uma linha não inclui essa linha. }
    if (Editor.BlockEnd.X = 1) and (Last > First) then Dec(Last);
  end;
  if First > Editor.Lines.Count then Exit;
  Last := Min(Last, Editor.Lines.Count);
  Content := '';
  for i := First to Last do
  begin
    if i > First then Content := Content + LineEnding;
    Content := Content + Editor.Lines[i - 1];
  end;
  Content := ToggleLineComment(Content);
  Editor.BeginUndoBlock;
  try
    Editor.TextBetweenPoints[Point(1, First), Point(Length(Editor.Lines[Last - 1]) + 1, Last)] := Content;
    Editor.BlockBegin := Point(1, First);
    Editor.BlockEnd := Point(Length(Editor.Lines[Last - 1]) + 1, Last);
  finally
    Editor.EndUndoBlock;
  end;
end;

procedure TfrmMain.actFormatSQLExecute(Sender: TObject);
var
  Tab: TEditorTab;
  Source, Formatted: String;
  HasSelection: Boolean;
begin
  Tab := ActiveTab;
  if not Assigned(Tab) then Exit;
  HasSelection := Trim(Tab.Editor.SelText) <> '';
  if HasSelection then
    Source := Tab.Editor.SelText
  else
    Source := Tab.Editor.Text;
  Formatted := FormatSQL(Source, Tab.Info.DBType);
  if Formatted = Source then Exit;
  if HasSelection then
    Tab.Editor.SelText := Formatted
  else
    Tab.ReplaceAllText(Formatted);
end;

procedure TfrmMain.actGoToLineExecute(Sender: TObject);
var
  Content: String;
  Line: Integer;
begin
  if not Assigned(ActiveTab) then Exit;
  Content := IntToStr(ActiveTab.Editor.CaretY);
  if not AskText(Format('Linha (1 a %d):', [Max(1, ActiveTab.Editor.Lines.Count)]), Content) then Exit;
  Line := StrToIntDef(Trim(Content), 0);
  if Line < 1 then Exit;
  ActiveTab.Selector.DiscardAutoSelection;
  ActiveTab.Editor.CaretXY := Point(1, Min(Line, Max(1, ActiveTab.Editor.Lines.Count)));
  if ActiveTab.Editor.CanFocus then ActiveTab.Editor.SetFocus;
end;

procedure TfrmMain.actFontExecute(Sender: TObject);
var
  i: Integer;
begin
  if Assigned(ActiveTab) then
    dlgFont.Font.Assign(ActiveTab.Editor.Font)
  else if FSettings.FontName <> '' then
  begin
    dlgFont.Font.Name := FSettings.FontName;
    dlgFont.Font.Size := FSettings.FontSize;
  end;
  if not dlgFont.Execute then Exit;
  FSettings.FontName := dlgFont.Font.Name;
  FSettings.FontSize := Abs(dlgFont.Font.Size);
  FSettings.Save(SettingsFile);
  for i := 0 to pgcEditors.PageCount - 1 do
    Tabs[i].ApplyFont;
end;

procedure TfrmMain.actAboutExecute(Sender: TObject);
begin
  with TfrmAbout.Create(nil) do
  try
    ShowModal;
  finally
    Free;
  end;
end;

{ Busca }

procedure TfrmMain.actFindExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) then Exit;
  if ActiveTab.Editor.SelAvail and not ActiveTab.Selector.AutoSelected and
     (ActiveTab.Editor.BlockBegin.Y = ActiveTab.Editor.BlockEnd.Y) then
    FFindDialog.FindText := ActiveTab.Editor.SelText;
  FReplaceDialog.CloseDialog;
  FFindDialog.Execute;
end;

procedure TfrmMain.actReplaceExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) then Exit;
  if ActiveTab.Editor.SelAvail and not ActiveTab.Selector.AutoSelected and
     (ActiveTab.Editor.BlockBegin.Y = ActiveTab.Editor.BlockEnd.Y) then
    FReplaceDialog.FindText := ActiveTab.Editor.SelText;
  FFindDialog.CloseDialog;
  FReplaceDialog.Execute;
end;

function OptionsOf(aDialog: TFindDialog): TSynSearchOptions;
begin
  Result := [];
  if frMatchCase in aDialog.Options then Include(Result, ssoMatchCase);
  if frWholeWord in aDialog.Options then Include(Result, ssoWholeWord);
end;

procedure TfrmMain.FindDialogFind(Sender: TObject);
begin
  FSearchText := TFindDialog(Sender).FindText;
  FSearchOptions := OptionsOf(TFindDialog(Sender));
  SearchNext(not (frDown in TFindDialog(Sender).Options));
end;

function TfrmMain.SearchNext(aBackwards: Boolean): Boolean;
var
  Editor: TSynEdit;
  Options: TSynSearchOptions;
  Origin: TPoint;
begin
  Result := False;
  if not Assigned(ActiveTab) or (FSearchText = '') then Exit;
  Editor := ActiveTab.Editor;
  ActiveTab.Selector.DiscardAutoSelection;
  Options := FSearchOptions;
  Origin := Editor.LogicalCaretXY;
  if aBackwards then
  begin
    Include(Options, ssoBackwards);
    { Parte do início do trecho encontrado, para não achá-lo de novo. }
    if Editor.SelAvail then Origin := Editor.BlockBegin;
  end
  else if Editor.SelAvail then
    Origin := Editor.BlockEnd;

  Result := Editor.SearchReplaceEx(FSearchText, '', Options, Origin) > 0;
  if not Result then
  begin
    { Continua do outro extremo do texto. }
    if aBackwards then
      Origin := Point(Length(Editor.Lines[Editor.Lines.Count - 1]) + 1, Editor.Lines.Count)
    else
      Origin := Point(1, 1);
    Result := (Editor.Lines.Count > 0) and (Editor.SearchReplaceEx(FSearchText, '', Options, Origin) > 0);
  end;
  if not Result then
    ShowInfo('O texto "' + FSearchText + '" não foi encontrado.');
end;

procedure TfrmMain.actFindNextExecute(Sender: TObject);
begin
  if FSearchText = '' then
    actFindExecute(Sender)
  else
    SearchNext(False);
end;

procedure TfrmMain.actFindPreviousExecute(Sender: TObject);
begin
  if FSearchText = '' then
    actFindExecute(Sender)
  else
    SearchNext(True);
end;

procedure TfrmMain.ReplaceDialogReplace(Sender: TObject);
var
  Editor: TSynEdit;
  Count: Integer;
  Matches: Boolean;
begin
  if not Assigned(ActiveTab) then Exit;
  Editor := ActiveTab.Editor;
  FSearchText := FReplaceDialog.FindText;
  FSearchOptions := OptionsOf(FReplaceDialog);
  if FSearchText = '' then Exit;

  if frReplaceAll in FReplaceDialog.Options then
  begin
    ActiveTab.Selector.DiscardAutoSelection;
    Count := Editor.SearchReplaceEx(FSearchText, FReplaceDialog.ReplaceText,
      FSearchOptions + [ssoReplaceAll, ssoEntireScope], Point(1, 1));
    ShowInfo(Format('%d ocorrência(s) substituída(s).', [Count]));
    Exit;
  end;

  if ssoMatchCase in FSearchOptions then
    Matches := Editor.SelText = FSearchText
  else
    Matches := UTF8CompareText(Editor.SelText, FSearchText) = 0;
  if Matches then
    Editor.SelText := FReplaceDialog.ReplaceText;
  SearchNext(False);
end;

{ Autocompletar }

procedure TfrmMain.EditorKeyPress(Sender: TObject; var Key: Char);
begin
  { Sugere depois de uma pausa na digitação de um nome ou de um ponto. }
  tmrCompletion.Enabled := False;
  FCompletionWaiting := False;
  tmrCompletion.Enabled := Key in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.'];
end;

procedure TfrmMain.tmrCompletionTimer(Sender: TObject);
var
  Editor: TSynEdit;
  Line, Content: String;
  Column: Integer;
begin
  tmrCompletion.Enabled := False;
  if not Assigned(ActiveTab) or cmpSQL.IsActive then Exit;
  Editor := ActiveTab.Editor;
  if not Editor.Focused then Exit;
  Line := Editor.LineText;
  Column := Editor.LogicalCaretXY.X - 1;
  if (Column < 1) or (Column > Length(Line)) then Exit;
  Content := '';
  while (Column > 0) and (Line[Column] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '.']) do
  begin
    Content := Line[Column] + Content;
    Dec(Column);
  end;
  if (Length(Content) >= 2) and not (Content[1] in ['0'..'9']) then
    Editor.CommandProcessor(cmpSQL.ExecCommandID, '', nil);
end;

procedure TfrmMain.CompletionExecute(Sender: TObject);
var
  Unused: Integer;
begin
  Unused := 0;
  CompletionSearch(Unused);
  { Não abre a lista quando a única sugestão é o que já foi digitado. }
  if (cmpSQL.ItemList.Count = 1) and SameText(cmpSQL.ItemList[0], cmpSQL.CurrentString) then
    cmpSQL.ItemList.Clear;
end;

procedure TfrmMain.CompletionSearch(var aPosition: Integer);
var
  Found: TStringList;
  Content: String;
  Start: Integer;
begin
  if not Assigned(ActiveTab) then Exit;
  { Enquanto se digita com a lista aberta, este evento vem antes de o editor
    receber o caractere; por isso o início da palavra é procurado no texto. }
  Content := ActiveTab.Editor.Text;
  Start := ActiveTab.CaretPosition;
  while (Start > 1) and (Content[Start - 1] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '$', #128..#255]) do
    Dec(Start);
  Found := TStringList.Create;
  try
    BuildCompletion(Content, Start, cmpSQL.CurrentString,
      ActiveTab.Info.DBType, GlobalConnManager.Find(ActiveTab.Info.aCodConn), FKeywords, Found);
    cmpSQL.ItemList.Assign(Found);
    FCompletionWaiting := Found.Count = 0;
  finally
    Found.Free;
  end;
  aPosition := 0;
  if cmpSQL.ItemList.Count = 0 then aPosition := -1;
end;

{ Histórico, favoritas, snippets, exportação e preferências }

procedure TfrmMain.PurgeOldHistory;
begin
  try
    PurgeHistory(FSettings.HistoryDays);
  except
    on E: Exception do LogError('Falha ao excluir o histórico antigo: ' + E.Message);
  end;
end;

{ True se alguma instrução pode gravar dados. }
function MayWrite(const aSQL: String; aType: TDBType): Boolean;
var
  Items: TSQLStatements;
  i: Integer;
begin
  Result := False;
  Items := SplitSQL(aSQL, aType);
  for i := 0 to High(Items) do
    if not IsRepeatable(Items[i].Text, aType) then Exit(True);
end;

procedure TfrmMain.RunAgain(aInfo: TConnectionInfo; const aSQL: String);
begin
  { O aviso de comando destrutivo já pede confirmação. }
  if MayWrite(aSQL, aInfo.DBType) and not (FSettings.WarnDestructive and
     (Length(FindDestructive(SplitSQL(aSQL, aInfo.DBType), aInfo.DBType)) > 0)) and not Confirm('Este comando pode alterar dados em "' + aInfo.aName +
    '". Deseja executá-lo?') then Exit;
  OpenQuery(aInfo, aSQL);
  actExecuteSQLExecute(nil);
end;

procedure TfrmMain.actQueryHistoryExecute(Sender: TObject);
var
  Form: TfrmHistory;
  Info: TConnectionInfo;
  Session: String;
begin
  Session := '';
  Info := SelectedInfo;
  if Assigned(ActiveTab) then
  begin
    Info := ActiveTab.Info;
    Session := ActiveTab.LastEntry.Session;
  end;
  if Assigned(Info) then
    Form := TfrmHistory.CreateFor(Info.aCodConn, Info.aName, Session)
  else
    Form := TfrmHistory.CreateFor(0, '', '');
  try
    if Form.ShowModal <> mrOK then Exit;
    if Form.Action = haInsert then
    begin
      if not Assigned(ActiveTab) then Exit;
      ActiveTab.ReplaceSelection(Form.SelectedText);
      if ActiveTab.Editor.CanFocus then ActiveTab.Editor.SetFocus;
    end
    else if Form.Action = haRun then
    begin
      { Sempre na conexão de origem, e não na da aba aberta. }
      Info := FindInfo(Form.Current.ConnCode);
      if Assigned(Info) then
        RunAgain(Info, Form.SelectedText)
      else
        ShowWarning('A conexão desta execução não existe mais.');
    end;
  finally
    Form.Free;
  end;
end;

procedure TfrmMain.actSavedQueriesExecute(Sender: TObject);
var
  Form: TfrmSavedSQL;
  Scopes: TStringList;
  Info: TConnectionInfo;
  Code, i: Integer;
begin
  Info := SelectedInfo;
  if Assigned(ActiveTab) then Info := ActiveTab.Info;
  Code := 0;
  if Assigned(Info) then Code := Info.aCodConn;
  Scopes := TStringList.Create;
  Form := nil;
  try
    for i := 0 to tvwConnection.Items.Count - 1 do
      if TObject(tvwConnection.Items[i].Data) is TConnectionInfo then
        Scopes.AddObject(TConnectionInfo(tvwConnection.Items[i].Data).aName,
          TObject(PtrInt(TConnectionInfo(tvwConnection.Items[i].Data).aCodConn)));
    Form := TfrmSavedSQL.CreateFor(skFavorite, Scopes, Code, Assigned(ActiveTab));
    if Form.ShowModal <> mrOK then Exit;
    if Form.Action = saInsert then
    begin
      ActiveTab.ReplaceSelection(Form.Current.SQL);
      if ActiveTab.Editor.CanFocus then ActiveTab.Editor.SetFocus;
    end
    else if Form.Action = saRun then
    begin
      if Form.Current.Scope <> 0 then Code := Form.Current.Scope;
      Info := FindInfo(Code);
      if Assigned(Info) then
        RunAgain(Info, Form.Current.SQL)
      else
        ShowWarning('Selecione uma conexão para executar a consulta.');
    end;
  finally
    Form.Free;
    Scopes.Free;
  end;
end;

procedure TfrmMain.actSaveQueryExecute(Sender: TObject);
begin
  if not Assigned(ActiveTab) then Exit;
  if Trim(ActiveTab.Editor.SelText) <> '' then
    SaveFavorite(ActiveTab.Editor.SelText, ActiveTab.Info.aCodConn)
  else
    SaveFavorite(ActiveTab.Editor.Text, ActiveTab.Info.aCodConn);
end;

procedure TfrmMain.InsertSnippet(aSnippet: TObject; aReplace: Integer);
var
  Snippet: TSavedSQL;
  Fields: TStringList;
  Line, Value, Content: String;
  i, Caret: Integer;
begin
  Snippet := TSavedSQL(aSnippet);
  Fields := TStringList.Create;
  try
    ListFields(Snippet.SQL, Fields);
    for i := 0 to Fields.Count - 1 do
    begin
      Value := Fields.ValueFromIndex[i];
      if not AskText(Snippet.Name + LineEnding + LineEnding + Fields.Names[i] + ':', Value) then Exit;
      Fields[i] := Fields.Names[i] + '=' + Value;
    end;
    { As demais linhas acompanham o recuo da atual. }
    Line := ActiveTab.Editor.LineText;
    i := 0;
    while (i < Length(Line)) and (Line[i + 1] in [' ', #9]) do Inc(i);
    if ActiveTab.Editor.SelAvail then i := 0;
    Content := FillSnippet(TrimRight(Snippet.SQL), Fields, Copy(Line, 1, i), Caret);
    ActiveTab.InsertText(Content, Caret, aReplace);
    if ActiveTab.Editor.CanFocus then ActiveTab.Editor.SetFocus;
  finally
    Fields.Free;
  end;
end;

procedure TfrmMain.actSnippetsExecute(Sender: TObject);
var
  Form: TfrmSavedSQL;
  Scopes: TStringList;
  Snippet: TSavedSQL;
  Kind: TDBType;
  Line: String;
  Stop, Start, Scope: Integer;
begin
  Scope := 0;
  if Assigned(ActiveTab) then
  begin
    Scope := Ord(ActiveTab.Info.DBType);
    { Com uma abreviação antes do cursor, troca-a pelo snippet. }
    if not ActiveTab.Editor.SelAvail then
    begin
      Line := ActiveTab.Editor.LineText;
      Stop := Min(ActiveTab.Editor.LogicalCaretXY.X - 1, Length(Line));
      Start := Stop;
      while (Start > 0) and (Line[Start] in ['A'..'Z', 'a'..'z', '0'..'9', '_']) do Dec(Start);
      Snippet := FindSnippet(Copy(Line, Start + 1, Stop - Start), Scope);
      if Assigned(Snippet) then
      try
        InsertSnippet(Snippet, Stop - Start);
        Exit;
      finally
        Snippet.Free;
      end;
    end;
  end;

  Scopes := TStringList.Create;
  Form := nil;
  try
    for Kind := Succ(dbUnknown) to High(TDBType) do
      Scopes.AddObject(DB_TYPE_NAMES[Kind], TObject(PtrInt(Ord(Kind))));
    Form := TfrmSavedSQL.CreateFor(skSnippet, Scopes, 0, Assigned(ActiveTab));
    if (Form.ShowModal = mrOK) and (Form.Action = saInsert) then
      InsertSnippet(Form.Current, 0);
  finally
    Form.Free;
    Scopes.Free;
  end;
end;

procedure TfrmMain.actExportExecute(Sender: TObject);
var
  Tab: TEditorTab;
  Page: TResultPage;
  Form: TfrmExport;
  Dialog: TSaveDialog;
  Exporter: TFileExporter;
  All: Boolean;
  FileName: String;
begin
  Tab := ActiveTab;
  if not Assigned(Tab) or Tab.Running or not Assigned(Tab.ActiveResult) then Exit;
  Page := Tab.ActiveResult;
  FExportOptions.DBType := Tab.Info.DBType;
  FExportOptions.TableName := GuessTableName(Page.SQL, Tab.Info.DBType);
  Form := TfrmExport.CreateFor(FExportOptions, Page.Data.RecordCount, Page.Truncated,
    IsRepeatable(Page.CurrentSQL, Tab.Info.DBType));
  try
    if Form.ShowModal <> mrOK then Exit;
    Form.ReadOptions(FExportOptions);
    All := Form.AllRows;
  finally
    Form.Free;
  end;

  { Diálogo próprio: o de salvar documentos mantém o filtro de scripts. }
  Dialog := TSaveDialog.Create(nil);
  try
    Dialog.Filter := Format('Arquivo %s (*.%s)|*.%1:s', [FORMAT_NAMES[FExportOptions.Format], FORMAT_EXTENSIONS[FExportOptions.Format]]);
    Dialog.DefaultExt := FORMAT_EXTENSIONS[FExportOptions.Format];
    Dialog.FileName := 'resultado.' + Dialog.DefaultExt;
    Dialog.Options := Dialog.Options + [ofOverwritePrompt, ofPathMustExist];
    if not Dialog.Execute then Exit;
    FileName := Dialog.FileName;
  finally
    Dialog.Free;
  end;

  try
    Exporter := CreateExporter(FileName, FExportOptions);
  except
    on E: Exception do
    begin
      ShowError('Não foi possível criar o arquivo: ' + E.Message);
      Exit;
    end;
  end;
  Tab.ExportResult(Page, Exporter, All);
end;

procedure TfrmMain.ApplyShortCuts;
var
  i: Integer;
  Item: TAction;
begin
  for i := 0 to aclMain.ActionCount - 1 do
  begin
    Item := TAction(aclMain.Actions[i]);
    Item.ShortCut := TextToShortCut(FSettings.GetShortCut(Item.Name, FDefaultShortCuts.Values[Item.Name]));
    Item.Hint := StringReplace(StringReplace(Item.Caption, '&', '', [rfReplaceAll]), '...', '', []);
    if Item.ShortCut <> 0 then Item.Hint := Item.Hint + ' (' + ShortCutToText(Item.ShortCut) + ')';
  end;
end;

procedure TfrmMain.actPreferencesExecute(Sender: TObject);
var
  Form: TfrmPreferences;
begin
  Form := TfrmPreferences.CreateFor(FSettings, aclMain, FDefaultShortCuts);
  try
    if Form.ShowModal <> mrOK then Exit;
  finally
    Form.Free;
  end;
  ApplyShortCuts;
  try
    FSettings.Save(SettingsFile);
  except
    on E: Exception do ShowError('Não foi possível gravar as preferências: ' + E.Message);
  end;
  PurgeOldHistory;
end;

procedure TfrmMain.SaveWindowLayout;
var
  Ini: TIniFile;
begin
  Ini := TIniFile.Create(LayoutFile);
  try
    Ini.WriteBool('MainWindow', 'Maximized', WindowState = wsMaximized);

    { Se estiver maximizada, RestoredLeft/Top/Width/Height preservam o
      tamanho/posição "normal" para restaurar na próxima abertura, em vez de
      gravar as coordenadas da janela maximizada. }
    if WindowState = wsMaximized then
    begin
      Ini.WriteInteger('MainWindow', 'Left', RestoredLeft);
      Ini.WriteInteger('MainWindow', 'Top', RestoredTop);
      Ini.WriteInteger('MainWindow', 'Width', RestoredWidth);
      Ini.WriteInteger('MainWindow', 'Height', RestoredHeight);
    end
    else
    begin
      Ini.WriteInteger('MainWindow', 'Left', Left);
      Ini.WriteInteger('MainWindow', 'Top', Top);
      Ini.WriteInteger('MainWindow', 'Width', Width);
      Ini.WriteInteger('MainWindow', 'Height', Height);
    end;

    Ini.WriteInteger('MainWindow', 'SplitterPosition', pnlExplorer.Width);
    Ini.WriteBool('MainWindow', 'Explorer', pnlExplorer.Visible);
  finally
    Ini.Free;
  end;
  try
    FSettings.Save(SettingsFile);
  except
    on E: Exception do LogError('Falha ao gravar as preferências: ' + E.Message);
  end;
end;

procedure TfrmMain.LoadWindowLayout;
var
  Ini: TIniFile;
  FileName: String;
  Title: TRect;
begin
  FileName := LayoutFile;
  if not FileExists(FileName) then
    FileName := LegacyLayoutFile;
  if not FileExists(FileName) then Exit;

  Ini := TIniFile.Create(FileName);
  try
    { Position=poScreenCenter (definido no .lfm) recentraliza a janela ao
      exibi-la, ignorando Left/Top atribuídos aqui, a menos que seja trocado
      para poDesigned antes. }
    Position := poDesigned;
    Left := Ini.ReadInteger('MainWindow', 'Left', Left);
    Top := Ini.ReadInteger('MainWindow', 'Top', Top);
    Width := Ini.ReadInteger('MainWindow', 'Width', Width);
    Height := Ini.ReadInteger('MainWindow', 'Height', Height);
    { Monitor desligado ou resolução menor: sem a barra de título à vista, a janela
      não poderia ser arrastada de volta. }
    Title := Bounds(Left, Top, Width, 30);
    if not Assigned(Screen.MonitorFromRect(Title, mdNull)) then
    begin
      Width := Min(Width, Screen.WorkAreaWidth);
      Height := Min(Height, Screen.WorkAreaHeight);
      Position := poScreenCenter;
    end;
    pnlExplorer.Width := EnsureRange(Ini.ReadInteger('MainWindow', 'SplitterPosition', pnlExplorer.Width), 120, 1200);
    pnlExplorer.Visible := Ini.ReadBool('MainWindow', 'Explorer', True);

    if Ini.ReadBool('MainWindow', 'Maximized', False) then
      WindowState := wsMaximized;
  finally
    Ini.Free;
  end;
end;

initialization
  { O Lazarus 5 grava esta propriedade, com o valor padrão, ao salvar o formulário;
    o 4 não a conhece e não abriria a janela. }
  RegisterPropertyToSkip(TSynCompletion, 'BackSpaceAction', '', '');

end.
