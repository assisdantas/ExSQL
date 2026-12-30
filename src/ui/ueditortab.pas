unit ueditortab;

{$mode ObjFPC}{$H+}

{ Aba de edição: documento, sessão de banco, execução, resultados e mensagens
  próprios. Abas diferentes executam ao mesmo tempo sem interferir entre si. }

interface

uses
  Classes, SysUtils, Forms, Controls, Graphics, ComCtrls, ExtCtrls, StdCtrls, Buttons, DB, DBGrids, BufDataset,
  SynEdit, SynEditTypes, SynHighlighterSQL, umessages, udbtypes, udbsession, uqueryexec, usqltext, utextfile, usettings,
  ublockselector, uexport, uhistorystore;

type
  TExecScope = (
    esSelection,   // seleção; sem seleção, o texto inteiro
    esStatement,   // instrução no cursor
    esAll);        // texto inteiro, ignorando a seleção

  TEditorTab = class;

  { Um conjunto de linhas. É dono dos dados, que ficam em memória. }
  TResultPage = class(TTabSheet)
  private
    FTab: TEditorTab;
    FSQL: String;             // instrução original, sem a ordenação aplicada aqui
    FCurrentSQL: String;
    FData: TBufDataset;
    FSource: TDataSource;
    FGrid: TDBGrid;
    FInfoPanel: TPanel;
    FInfoLabel: TLabel;
    FLoadAll: TBitBtn;
    FTruncated: Boolean;
    FMemoryLimited: Boolean;
    procedure LoadAllClick(Sender: TObject);
    procedure TitleClick(Column: TColumn);
    procedure UpdateTitles;
  public
    constructor CreateFor(aTab: TEditorTab; aItem: TExecResult);
    destructor Destroy; override;
    procedure ShowItem(aItem: TExecResult);
    property Data: TBufDataset read FData;
    property Grid: TDBGrid read FGrid;
    property SQL: String read FSQL;
    property CurrentSQL: String read FCurrentSQL;
    property Truncated: Boolean read FTruncated;
  end;

  TEditorTab = class(TTabSheet)
  private
    FInfo: TConnectionInfo;
    FSession: TDBSession;
    FSettings: TSettings;
    FEditor: TSynEdit;
    FHighlighter: TSynSQLSyn;
    FSelector: TSQLBlockSelector;
    FResults: TPageControl;
    FMessages: TMemo;
    FMessagesPanel, FWorkPanel: TPanel;
    FMessagesBar, FResultsBar: TSplitter;
    FThread: TSQLExecThread;
    FCancelThread: TCancelThread;
    FCancelTries: Integer;
    FReloadPage: TResultPage;    // resultado a substituir, ao ordenar ou carregar tudo
    FExecText: String;
    FLastEntry: THistoryEntry;
    FExportPage: TResultPage;    // resultado refeito só para exportar
    FExporting: Boolean;         // exportando linhas já carregadas
    FExportCanceled: Boolean;
    FExportPumped: QWord;
    FExecCount: Integer;         // instruções enviadas
    FExecLine: Integer;          // linha do editor onde começa o texto executado
    FStartNs: Int64;
    FErrorLine: Integer;
    FFileName: String;
    FFormat: TTextFormat;
    FSuspended: Boolean;
    FRecoveryId: Integer;
    FNeedsBackup: Boolean;
    FOnStateChanged: TNotifyEvent;
    FOnExecuted: TNotifyEvent;
    procedure WorkResize(Sender: TObject);
    procedure SplitterMoved(Sender: TObject);
    procedure SpecialLineColors(Sender: TObject; Line: Integer; var Special: Boolean; var FG, BG: TColor);
    procedure EditorStatusChange(Sender: TObject; Changes: TSynStatusChanges);
    procedure EditorChange(Sender: TObject);
    procedure ThreadDone(Sender: TObject);
    procedure CancelDone(Sender: TObject);
    function ConfirmDestructive(const aStatements: TSQLStatements): Boolean;
    procedure StartThread(const aStatements: TSQLStatements; aMaxRows: Integer; aSink: TRowSink = nil);
    procedure FinishExport(aThread: TSQLExecThread);
    procedure SaveExport(aExporter: TFileExporter);
    function ExportStep: Boolean;
    procedure NotifyExecuted(aStatus: THistoryStatus; aThread: TSQLExecThread);
    procedure FinishReload(aItem: TExecResult);
    procedure ShowResults(aThread: TSQLExecThread);
    procedure ReportError(aItem: TExecResult);
    procedure SetErrorLine(aLine: Integer);
    procedure Changed;
    procedure UpdateCaption;
    function GetRunning: Boolean;
    function GetModified: Boolean;
    function GetHasPendingWork: Boolean;
    function GetAutoCommit: Boolean;
    procedure SetAutoCommit(aValue: Boolean);
    function GetActiveResult: TResultPage;
    function GetElapsedNs: Int64;
  public
    constructor CreateTab(aPages: TPageControl; aInfo: TConnectionInfo; aSettings: TSettings);
    destructor Destroy; override;

    procedure ExecuteText(aScope: TExecScope);
    { Repete a consulta de um resultado e o substitui. }
    procedure Reload(aPage: TResultPage; const aSQL: String; aMaxRows: Integer);
    { Grava as linhas de aPage; com aAll, refaz a consulta e grava todas, sem
      carregá-las na memória. Passa a ser dono de aExporter. }
    procedure ExportResult(aPage: TResultPage; aExporter: TFileExporter; aAll: Boolean);
    { Pede ao banco que pare o comando atual. }
    procedure Cancel;
    { Solta a execução em andamento e recomeça com uma sessão nova. }
    procedure Abandon;
    { True se só resta abandonar: o driver não cancela ou o pedido não surtiu efeito. }
    function MustAbandon: Boolean;
    function CanAbandon: Boolean;
    procedure Commit;
    procedure Rollback;
    { Fecha a sessão, desfazendo pendências. Executar de novo exige reconectar. }
    procedure Suspend;
    { Passa a usar aInfo em uma sessão nova, aberta na próxima execução. }
    procedure Reconnect(aInfo: TConnectionInfo);

    procedure LoadFromFile(const aFileName: String);
    procedure SaveToFile(const aFileName: String);
    procedure Recover(const aFileName, aText: String);
    procedure ReplaceSelection(const aText: String);
    { Substitui os aReplace caracteres antes do cursor e o leva para aCaret,
      posição em aText. }
    procedure InsertText(const aText: String; aCaret, aReplace: Integer);
    procedure ReplaceAllText(const aText: String);
    procedure ApplyFont;
    { Posição e tamanho dos resultados e das mensagens, conforme as preferências. }
    procedure ApplyPanels;
    procedure AddMessage(const aText: String);
    { Posição do cursor no texto do editor, a partir de 1. }
    function CaretPosition: Integer;

    property Info: TConnectionInfo read FInfo;
    property Session: TDBSession read FSession;
    property Editor: TSynEdit read FEditor;
    property Selector: TSQLBlockSelector read FSelector;
    property Highlighter: TSynSQLSyn read FHighlighter;
    property Results: TPageControl read FResults;
    property MessagesPanel: TPanel read FMessagesPanel;
    property ActiveResult: TResultPage read GetActiveResult;
    property Messages: TMemo read FMessages;
    property Running: Boolean read GetRunning;
    property ElapsedNs: Int64 read GetElapsedNs;
    property Suspended: Boolean read FSuspended;
    property HasPendingWork: Boolean read GetHasPendingWork;
    property AutoCommit: Boolean read GetAutoCommit write SetAutoCommit;
    property FileName: String read FFileName;
    property Modified: Boolean read GetModified;
    property ErrorLine: Integer read FErrorLine;
    { Usados pela cópia de recuperação. }
    property RecoveryId: Integer read FRecoveryId write FRecoveryId;
    property NeedsBackup: Boolean read FNeedsBackup write FNeedsBackup;
    property OnStateChanged: TNotifyEvent read FOnStateChanged write FOnStateChanged;
    { Execução terminada, com ou sem erro; ver LastEntry. }
    property OnExecuted: TNotifyEvent read FOnExecuted write FOnExecuted;
    property LastEntry: THistoryEntry read FLastEntry;
  end;

function DialectFor(aType: TDBType): TSQLDialect;
function FormatElapsed(aNs: Int64): String;

implementation

uses
  Math, Grids, RegExpr, ucatalog, ulog, uicons, utheme;

function DialectFor(aType: TDBType): TSQLDialect;
begin
  case aType of
    dbMSSQL: Result := sqlMSSQL2K;
    dbFirebird: Result := sqlFirebird30;
    dbPostgres: Result := sqlPostgres;
    dbMySQL, dbMariaDB: Result := sqlMySQL;
    dbSQLite3: Result := sqlSQLite;
    dbOracle: Result := sqlOracle;
    else Result := sqlStandard;
  end;
end;

function FormatElapsed(aNs: Int64): String;
var
  Ms: Int64;
begin
  Ms := aNs div 1000000;
  if Ms < 1000 then
    Result := Format('%d,%.3d ms', [Ms, (aNs div 1000) mod 1000])
  else
    Result := Format('%.2d:%.2d:%.2d,%.3d', [Ms div 3600000, (Ms div 60000) mod 60, (Ms div 1000) mod 60, Ms mod 1000]);
end;

{ TResultPage }

constructor TResultPage.CreateFor(aTab: TEditorTab; aItem: TExecResult);
begin
  inherited Create(aTab.Results);
  FTab := aTab;
  PageControl := aTab.Results;
  ImageIndex := IconIndex('table');
  FSQL := aItem.SQL;

  FInfoPanel := TPanel.Create(Self);
  FInfoPanel.Parent := Self;
  FInfoPanel.Align := alBottom;
  FInfoPanel.Height := 28;
  FInfoPanel.BevelOuter := bvNone;
  FInfoLabel := TLabel.Create(Self);
  FInfoLabel.Parent := FInfoPanel;
  FInfoLabel.Align := alClient;
  FInfoLabel.Layout := tlCenter;
  FInfoLabel.BorderSpacing.Left := 6;
  FLoadAll := TBitBtn.Create(Self);
  FLoadAll.Parent := FInfoPanel;
  FLoadAll.Align := alRight;
  FLoadAll.AutoSize := True;
  FLoadAll.Caption := 'Carregar todas';
  FLoadAll.OnClick := @LoadAllClick;
  SetButtonIcon(FLoadAll, 'load-all');

  FSource := TDataSource.Create(Self);
  FGrid := TDBGrid.Create(Self);
  FGrid.Parent := Self;
  FGrid.Align := alClient;
  FGrid.TitleStyle := Grids.tsNative;
  { A grade é só para consulta: alterações são feitas por SQL. }
  FGrid.Options := FGrid.Options - [dgEditing] + [dgDisplayMemoText];
  FGrid.ReadOnly := True;
  FGrid.GridLineColor := ThemeColors.GridLine;
  FGrid.DataSource := FSource;
  FGrid.OnTitleClick := @TitleClick;
  ShowItem(aItem);
end;

destructor TResultPage.Destroy;
begin
  if Assigned(FSource) then FSource.DataSet := nil;
  FData.Free;
  inherited Destroy;
end;

procedure TResultPage.ShowItem(aItem: TExecResult);
begin
  FSource.DataSet := nil;
  FreeAndNil(FData);
  FCurrentSQL := aItem.SQL;
  FTruncated := aItem.Truncated;
  FMemoryLimited := aItem.MemoryLimited;
  FData := aItem.ExtractData;
  { As colunas anteriores pertencem a outro conjunto de campos. }
  FGrid.Columns.Clear;
  FSource.DataSet := FData;
  UpdateTitles;

  if FTruncated then
    FInfoLabel.Caption := Format('Primeiras %d linhas. Há mais no banco.', [FData.RecordCount])
  else if FData.RecordCount = 1 then
    FInfoLabel.Caption := '1 linha'
  else
    FInfoLabel.Caption := Format('%d linhas', [FData.RecordCount]);
  FLoadAll.Visible := FTruncated and not FMemoryLimited;
  FLoadAll.Enabled := IsRepeatable(FCurrentSQL, FTab.Info.DBType);
  if FMemoryLimited then
    FInfoLabel.Caption := FInfoLabel.Caption + ' O restante não cabe na memória reservada; exporte ou filtre a consulta.'
  else if FTruncated and not FLoadAll.Enabled then
    FInfoLabel.Caption := FInfoLabel.Caption + ' Para ver todas, aumente o limite nas preferências.';
end;

procedure TResultPage.UpdateTitles;
var
  i: Integer;
  Arrow: String;
begin
  for i := 0 to FGrid.Columns.Count - 1 do
    if Assigned(FGrid.Columns[i].Field) then
    begin
      case GetSortDirection(FCurrentSQL, FGrid.Columns[i].Field.Index + 1, FGrid.Columns[i].Field.FieldName) of
        'ASC': Arrow := ' ↑';
        'DESC': Arrow := ' ↓';
        else Arrow := '';
      end;
      FGrid.Columns[i].Title.Caption := FGrid.Columns[i].Field.FieldName + ' : ' +
        FriendlyFieldTypeName(FGrid.Columns[i].Field.DataType) + Arrow;
    end;
end;

procedure TResultPage.LoadAllClick(Sender: TObject);
begin
  FTab.Reload(Self, FCurrentSQL, 0);
end;

procedure TResultPage.TitleClick(Column: TColumn);
var
  Direction: String;
  Index: Integer;
begin
  if FTab.Running or not Assigned(Column.Field) or FData.IsEmpty then Exit;
  { A ordenação refaz a consulta; comandos que gravam não são repetidos. }
  if not IsRepeatable(FCurrentSQL, FTab.Info.DBType) then Exit;
  { A posição da coluna funciona também para nomes repetidos ou com espaços. }
  Index := Column.Field.Index + 1;
  Direction := 'ASC';
  if GetSortDirection(FCurrentSQL, Index, Column.Field.FieldName) = 'ASC' then
    Direction := 'DESC';
  { Um resultado limitado continua limitado. }
  FTab.Reload(Self, BuildSortedSQL(FCurrentSQL, Index, Direction), IfThen(FTruncated, FTab.FSettings.MaxRows, 0));
end;

{ TEditorTab }

{ Identifica a aba no histórico, inclusive entre aberturas do ExSQL. }
function NewSessionName: String;
var
  Id: TGUID;
begin
  CreateGUID(Id);
  Result := GUIDToString(Id);
end;

constructor TEditorTab.CreateTab(aPages: TPageControl; aInfo: TConnectionInfo; aSettings: TSettings);
begin
  inherited Create(aPages);
  FInfo := aInfo.Clone;
  FSettings := aSettings;
  FSession := TDBSession.Create(FInfo);
  FSession.AutoCommit := FSettings.AutoCommit;
  FErrorLine := -1;
  FLastEntry := Default(THistoryEntry);
  FLastEntry.Session := NewSessionName;
  PageControl := aPages;

  FMessagesPanel := TPanel.Create(Self);
  FMessagesPanel.Parent := Self;
  FMessagesPanel.Align := alBottom;
  FMessagesPanel.BevelOuter := bvNone;
  FMessages := TMemo.Create(Self);
  FMessages.Parent := FMessagesPanel;
  FMessages.Align := alClient;
  FMessages.ReadOnly := True;
  FMessages.ScrollBars := ssAutoBoth;
  FMessagesBar := TSplitter.Create(Self);
  FMessagesBar.Parent := Self;
  FMessagesBar.Align := alBottom;
  FMessagesBar.AutoSnap := False;
  FMessagesBar.MinSize := 40;
  FMessagesBar.OnMoved := @SplitterMoved;

  FWorkPanel := TPanel.Create(Self);
  FWorkPanel.Parent := Self;
  FWorkPanel.Align := alClient;
  FWorkPanel.BevelOuter := bvNone;

  FEditor := TSynEdit.Create(Self);
  FEditor.Parent := FWorkPanel;
  FEditor.Align := alClient;
  FHighlighter := TSynSQLSyn.Create(Self);
  FHighlighter.SQLDialect := DialectFor(FInfo.DBType);
  FHighlighter.CommentAttri.Foreground := ThemeColors.Comment;
  FHighlighter.KeyAttri.Foreground := ThemeColors.Keyword;
  FHighlighter.StringAttri.Foreground := ThemeColors.Text;
  FHighlighter.NumberAttri.Foreground := ThemeColors.Number;
  FEditor.Highlighter := FHighlighter;
  FEditor.Color := clWindow;
  FEditor.Font.Color := clWindowText;
  FEditor.LineHighlightColor.Background := ThemeColors.CurrentLine;
  FEditor.RightEdgeColor := ThemeColors.GridLine;
  FEditor.Gutter.SeparatorPart.MarkupInfo.Foreground := ThemeColors.GridLine;
  FEditor.Gutter.SeparatorPart.MarkupInfo.Background := clWindow;
  FEditor.Gutter.LineNumberPart.MarkupInfo.Foreground := clGrayText;
  FEditor.Options := FEditor.Options + [eoTabIndent, eoTabsToSpaces, eoAutoIndent, eoBracketHighlight];
  FEditor.TabWidth := 2;
  FEditor.BlockIndent := 2;
  FEditor.OnSpecialLineColors := @SpecialLineColors;
  FEditor.OnStatusChange := @EditorStatusChange;
  FEditor.OnChange := @EditorChange;
  ApplyFont;
  FSelector := TSQLBlockSelector.Create(Self, FEditor);
  FEditor.OnClick := @FSelector.EditorClick;

  FResults := TPageControl.Create(Self);
  FResults.Parent := FWorkPanel;
  FResults.ShowTabs := False;
  FResults.Images := Icons;
  FResultsBar := TSplitter.Create(Self);
  FResultsBar.Parent := FWorkPanel;
  FResultsBar.AutoSnap := False;
  FResultsBar.MinSize := 60;
  FResultsBar.OnMoved := @SplitterMoved;
  FWorkPanel.OnResize := @WorkResize;
  ApplyPanels;
  UpdateCaption;
end;

destructor TEditorTab.Destroy;
begin
  FOnStateChanged := nil;
  FOnExecuted := nil;
  { Quem fecha a aba já tratou execuções; isto cobre o encerramento forçado. }
  if Assigned(FThread) then
  begin
    FThread.Abandon;
    FSession := nil;
  end;
  if Assigned(FCancelThread) then
  begin
    { A sessão ainda está em uso pelo pedido de cancelamento. }
    FCancelThread.OnTerminate := nil;
    FSession := nil;
  end;
  { Os resultados dependem de componentes que seriam destruídos antes deles. }
  FreeAndNil(FResults);
  FSession.Free;
  FInfo.Free;
  inherited Destroy;
end;

procedure TEditorTab.ApplyPanels;
begin
  DisableAlign;
  try
    FMessagesPanel.Height := Scale96ToForm(FSettings.MessagesHeight);
    FMessagesPanel.Visible := FSettings.ShowMessages;
    FMessagesBar.Visible := FSettings.ShowMessages;
    { A barra precisa ficar entre os painéis. }
    FMessagesBar.Top := FMessagesPanel.Top - 1;

    if FSettings.ResultsBeside then
    begin
      FResults.Align := alRight;
      FResultsBar.Align := alRight;
      FResultsBar.Cursor := crHSplit;
      FResults.Left := FWorkPanel.ClientWidth;
      FResultsBar.Left := FResults.Left - 1;
    end
    else
    begin
      FResults.Align := alBottom;
      FResultsBar.Align := alBottom;
      FResultsBar.Cursor := crVSplit;
      FResults.Top := FWorkPanel.ClientHeight;
      FResultsBar.Top := FResults.Top - 1;
    end;
  finally
    EnableAlign;
  end;
  WorkResize(nil);
end;

{ Mantém a proporção ao redimensionar a janela. }
procedure TEditorTab.WorkResize(Sender: TObject);
begin
  if FSettings.ResultsBeside then
    FResults.Width := FWorkPanel.ClientWidth * FSettings.ResultsShare div 100
  else
    FResults.Height := FWorkPanel.ClientHeight * FSettings.ResultsShare div 100;
end;

procedure TEditorTab.SplitterMoved(Sender: TObject);
var
  Share: Integer;
begin
  if Sender = FMessagesBar then
    FSettings.MessagesHeight := ScaleFormTo96(FMessagesPanel.Height)
  else
  begin
    if FSettings.ResultsBeside then
      Share := Round(100 * FResults.Width / Max(1, FWorkPanel.ClientWidth))
    else
      Share := Round(100 * FResults.Height / Max(1, FWorkPanel.ClientHeight));
    FSettings.ResultsShare := EnsureRange(Share, 10, 90);
  end;
end;

procedure TEditorTab.ApplyFont;
begin
  if FSettings.FontName <> '' then FEditor.Font.Name := FSettings.FontName;
  if FSettings.FontSize > 0 then FEditor.Font.Size := FSettings.FontSize;
end;

procedure TEditorTab.Changed;
begin
  UpdateCaption;
  if Assigned(FOnStateChanged) then FOnStateChanged(Self);
end;

procedure TEditorTab.UpdateCaption;
var
  Content, Icon: String;
begin
  if FFileName <> '' then
    Content := ExtractFileName(FFileName)
  else
    Content := 'Editor';
  if Modified then Content := Content + '*';
  Content := Content + ' <' + FInfo.aName + '>';
  if Caption <> Content then Caption := Content;
  if Running then
    Icon := 'loading'
  else if FSuspended then
    Icon := 'disconnect'
  else if HasPendingWork then
    Icon := 'pending'
  else
    Icon := 'sql-editor';
  if ImageIndex <> IconIndex(Icon) then ImageIndex := IconIndex(Icon);
end;

function TEditorTab.GetRunning: Boolean;
begin
  { Um pedido de cancelamento atrasado atingiria a execução seguinte. }
  Result := Assigned(FThread) or Assigned(FCancelThread) or FExporting;
end;

function TEditorTab.GetElapsedNs: Int64;
begin
  Result := MonotonicNs - FStartNs;
end;

function TEditorTab.GetModified: Boolean;
begin
  Result := FEditor.Modified and ((FFileName <> '') or (Trim(FEditor.Text) <> ''));
end;

function TEditorTab.GetHasPendingWork: Boolean;
begin
  Result := not Running and FSession.Transaction.HasPendingWork;
end;

function TEditorTab.GetAutoCommit: Boolean;
begin
  Result := FSession.AutoCommit;
end;

procedure TEditorTab.SetAutoCommit(aValue: Boolean);
begin
  if Running or (FSession.AutoCommit = aValue) then Exit;
  if aValue and HasPendingWork then
    raise Exception.Create('Use Commit ou Rollback antes de ativar o autocommit.');
  FSession.AutoCommit := aValue;
  Changed;
end;

function TEditorTab.GetActiveResult: TResultPage;
begin
  Result := nil;
  if FResults.ActivePage is TResultPage then
    Result := TResultPage(FResults.ActivePage);
end;

function TEditorTab.CaretPosition: Integer;
var
  i: Integer;
  Caret: TPoint;
begin
  Caret := FEditor.LogicalCaretXY;
  Result := 1;
  for i := 0 to Caret.Y - 2 do
    if i < FEditor.Lines.Count then
      Inc(Result, Length(FEditor.Lines[i]) + Length(LineEnding));
  if Caret.Y <= FEditor.Lines.Count then
    Inc(Result, Min(Caret.X - 1, Length(FEditor.Lines[Caret.Y - 1])));
end;

procedure TEditorTab.AddMessage(const aText: String);
begin
  FMessages.Lines.Add(GetDateTime + ': ' + aText);
  FMessages.SelStart := Length(FMessages.Text);
end;

procedure TEditorTab.SetErrorLine(aLine: Integer);
begin
  if FErrorLine = aLine then Exit;
  FErrorLine := aLine;
  FEditor.Invalidate;
end;

procedure TEditorTab.SpecialLineColors(Sender: TObject; Line: Integer; var Special: Boolean; var FG, BG: TColor);
begin
  if Line <> FErrorLine then Exit;
  Special := True;
  BG := ThemeColors.ErrorLine;
  FG := ThemeColors.ErrorText;
end;

procedure TEditorTab.EditorChange(Sender: TObject);
begin
  SetErrorLine(-1);
  FNeedsBackup := True;
end;

procedure TEditorTab.EditorStatusChange(Sender: TObject; Changes: TSynStatusChanges);
begin
  if scModified in Changes then UpdateCaption;
end;

{ Execução }

procedure TEditorTab.StartThread(const aStatements: TSQLStatements; aMaxRows: Integer; aSink: TRowSink);
begin
  FCancelTries := 0;
  FStartNs := MonotonicNs;
  FExecCount := Length(aStatements);
  FThread := TSQLExecThread.Create(FSession, aStatements, aMaxRows, @ThreadDone, aSink);
  FThread.Start;
  Changed;
end;

{ Um só aviso por execução. }
function TEditorTab.ConfirmDestructive(const aStatements: TSQLStatements): Boolean;
const
  MAX_SHOWN = 8;
var
  Found: TSQLWarnings;
  Content: String;
  i: Integer;
begin
  Result := True;
  if not FSettings.WarnDestructive then Exit;
  Found := FindDestructive(aStatements, FInfo.DBType);
  if Length(Found) = 0 then Exit;
  Content := 'Estes comandos excluem objetos ou atingem todas as linhas, em "' + FInfo.aName + '":' + LineEnding;
  for i := 0 to High(Found) do
    if i < MAX_SHOWN then
      Content := Content + LineEnding + Format('Linha %d: %s', [FExecLine + Found[i].Line - 1, Found[i].Text]);
  if Length(Found) > MAX_SHOWN then
    Content := Content + LineEnding + Format('e mais %d.', [Length(Found) - MAX_SHOWN]);
  if FSession.AutoCommit then
    Content := Content + LineEnding + LineEnding + 'O autocommit está ativo: não será possível desfazer com Rollback.'
  else
    for i := 0 to High(aStatements) do
      if CommitsImplicitly(aStatements[i].Text, FInfo.DBType) then
      begin
        Content := Content + LineEnding + LineEnding +
          'Este banco confirma sozinho comandos como DROP e TRUNCATE: não será possível desfazer com Rollback.';
        Break;
      end;
  Result := Confirm(Content, 'Executar');
end;

procedure TEditorTab.ExecuteText(aScope: TExecScope);
var
  Statements: TSQLStatements;
  Index: Integer;
begin
  if Running then Exit;
  FExecLine := 1;
  FExecText := FEditor.Text;
  if (aScope = esSelection) and (Trim(FEditor.SelText) <> '') then
  begin
    FExecText := FEditor.SelText;
    FExecLine := FEditor.BlockBegin.Y;
  end;

  Statements := SplitSQL(FExecText, FInfo.DBType);
  if aScope = esStatement then
  begin
    Index := StatementAt(Statements, CaretPosition);
    if Index >= 0 then
    begin
      Statements := Copy(Statements, Index, 1);
      FExecText := Statements[0].Text;
    end;
  end;
  if Length(Statements) = 0 then
    raise Exception.Create('Não há instrução SQL para executar.');
  if not ConfirmDestructive(Statements) then Exit;

  FReloadPage := nil;
  FLastEntry.Started := FormatDateTime('yyyy"-"mm"-"dd hh":"nn":"ss', Now);
  SetErrorLine(-1);
  FMessages.Clear;
  while FResults.PageCount > 0 do
    FResults.Pages[0].Free;
  FResults.ShowTabs := False;
  StartThread(Statements, FSettings.MaxRows);
end;

procedure TEditorTab.Reload(aPage: TResultPage; const aSQL: String; aMaxRows: Integer);
var
  Statements: TSQLStatements;
begin
  if Running then Exit;
  SetLength(Statements, 1);
  Statements[0] := Default(TSQLStatement);
  Statements[0].Text := aSQL;
  Statements[0].Line := 1;
  FReloadPage := aPage;
  StartThread(Statements, aMaxRows);
end;

procedure TEditorTab.ExportResult(aPage: TResultPage; aExporter: TFileExporter; aAll: Boolean);
var
  Statements: TSQLStatements;
  Data: TBufDataset;
  Row: Integer;
begin
  if Running then
  begin
    aExporter.Free;
    Exit;
  end;
  if aAll then
  begin
    SetLength(Statements, 1);
    Statements[0] := Default(TSQLStatement);
    Statements[0].Text := aPage.CurrentSQL;
    Statements[0].Line := 1;
    FReloadPage := nil;
    FExportPage := aPage;
    StartThread(Statements, 0, aExporter);
    Exit;
  end;

  { As linhas pertencem à grade, que só pode ser usada na thread principal; a tela
    é atendida a cada intervalo. }
  Data := aPage.Data;
  Row := Data.RecNo;
  FExporting := True;
  FExportCanceled := False;
  FExportPumped := GetTickCount64;
  FCancelTries := 0;
  FStartNs := MonotonicNs;
  Changed;
  Data.DisableControls;
  try
    try
      Data.First;
      SendRows(Data, DataColumns(Data), aExporter, @ExportStep);
      SaveExport(aExporter);
    except
      on E: EExecutionCanceled do AddMessage('Exportação cancelada. Nenhum arquivo foi gravado.');
      on E: Exception do AddMessage('Não foi possível exportar: ' + Trim(E.Message));
    end;
  finally
    aExporter.Free;
    if not Data.IsEmpty then Data.RecNo := Max(Row, 1);
    Data.EnableControls;
    FExporting := False;
    Changed;
  end;
end;

function TEditorTab.ExportStep: Boolean;
begin
  if GetTickCount64 - FExportPumped > 100 then
  begin
    Application.ProcessMessages;
    FExportPumped := GetTickCount64;
  end;
  Result := FExportCanceled;
end;

procedure TEditorTab.SaveExport(aExporter: TFileExporter);
begin
  aExporter.Save;
  AddMessage(Format('%d linha(s) exportada(s) para "%s". Tempo: %s',
    [aExporter.Count, aExporter.FileName, FormatElapsed(GetElapsedNs)]));
  if aExporter.Warning <> '' then AddMessage('Atenção: ' + aExporter.Warning);
end;

procedure TEditorTab.FinishExport(aThread: TSQLExecThread);
var
  Error: String;
begin
  Error := aThread.ErrorMessage;
  if (Error = '') and (aThread.Results.Count > 0) then
    Error := TExecResult(aThread.Results.Last).ErrorMessage;
  if aThread.Canceled then
    AddMessage('Exportação cancelada. Nenhum arquivo foi gravado.')
  else if Error <> '' then
    AddMessage('Não foi possível exportar: ' + Trim(Error))
  else
    try
      SaveExport(aThread.Sink as TFileExporter);
    except
      on E: Exception do AddMessage('Não foi possível exportar: ' + Trim(E.Message));
    end;
end;

{ Avisa o término de uma execução pedida no editor. aThread é nil ao abandonar. }
procedure TEditorTab.NotifyExecuted(aStatus: THistoryStatus; aThread: TSQLExecThread);
var
  Item: TExecResult;
begin
  FLastEntry.ConnCode := FInfo.aCodConn;
  FLastEntry.ConnName := FInfo.aName;
  FLastEntry.DBType := FInfo.DBType;
  FLastEntry.SQL := FExecText;
  FLastEntry.Status := aStatus;
  FLastEntry.DurationMs := GetElapsedNs div 1000000;
  FLastEntry.Rows := -1;
  FLastEntry.ErrorText := '';
  if Assigned(aThread) then
  begin
    FLastEntry.DurationMs := aThread.ElapsedNs div 1000000;
    FLastEntry.ErrorText := Trim(aThread.ErrorMessage);
    if aThread.Results.Count > 0 then
    begin
      Item := TExecResult(aThread.Results.Last);
      if Item.ErrorMessage <> '' then FLastEntry.ErrorText := Trim(Item.ErrorMessage);
      { Em um script, a soma misturaria linhas lidas e alteradas. }
      if FExecCount = 1 then FLastEntry.Rows := Item.RowsAffected;
    end;
  end;
  if Assigned(FOnExecuted) then FOnExecuted(Self);
end;

procedure TEditorTab.ThreadDone(Sender: TObject);
var
  Thread: TSQLExecThread;
  Failed: Boolean;
begin
  Thread := TSQLExecThread(Sender);
  FThread := nil;
  Failed := Thread.ErrorMessage <> '';
  if Assigned(FExportPage) then
    FinishExport(Thread)
  else if Failed then
    AddMessage('Não foi possível conectar: ' + Trim(Thread.ErrorMessage))
  else if Assigned(FReloadPage) then
  begin
    if Thread.Results.Count > 0 then
      FinishReload(TExecResult(Thread.Results.Last));
  end
  else
  begin
    ShowResults(Thread);
    Failed := (Thread.Results.Count > 0) and (TExecResult(Thread.Results.Last).ErrorMessage <> '');
  end;

  if FSession.Transaction.HasPendingWork then
    AddMessage('Transação aberta. Use Commit para aplicar ou Rollback para desfazer.');
  if not Assigned(FReloadPage) and not Assigned(FExportPage) then
    if not Failed then
      NotifyExecuted(hsSuccess, Thread)
    else if Thread.Canceled then
      NotifyExecuted(hsCanceled, Thread)
    else
      NotifyExecuted(hsError, Thread);
  FReloadPage := nil;
  FExportPage := nil;
  Changed;
end;

procedure TEditorTab.FinishReload(aItem: TExecResult);
begin
  if aItem.ErrorMessage <> '' then
    AddMessage('Não foi possível refazer a consulta: ' + Trim(aItem.ErrorMessage))
  else if Assigned(aItem.Data) then
    FReloadPage.ShowItem(aItem);
end;

procedure TEditorTab.ShowResults(aThread: TSQLExecThread);
var
  i: Integer;
  Item: TExecResult;
  Page: TResultPage;
  Prefix, Content: String;
begin
  for i := 0 to aThread.Results.Count - 1 do
  begin
    Item := TExecResult(aThread.Results[i]);
    Prefix := '';
    if FExecCount > 1 then
      Prefix := Format('Instrução %d (linha %d): ', [i + 1, FExecLine + Item.Line - 1]);

    if Item.ErrorMessage <> '' then
    begin
      if aThread.Canceled then
        AddMessage(Prefix + 'Execução cancelada pelo usuário.')
      else
      begin
        AddMessage(Prefix + 'Erro: ' + Trim(Item.ErrorMessage));
        ReportError(Item);
      end;
      Continue;
    end;

    if Item.Truncated then
      Content := Format('primeiras %d linhas carregadas; há mais no banco', [Item.RowsAffected])
    else if Assigned(Item.Data) then
      Content := Format('%d linha(s) retornada(s)', [Item.RowsAffected])
    else if Item.RowsAffected >= 0 then
      Content := Format('%d linha(s) afetada(s)', [Item.RowsAffected])
    else
      Content := 'concluída';
    AddMessage(Prefix + Content + '. Tempo: ' + FormatElapsed(Item.ElapsedNs));
    if Item.Note <> '' then AddMessage(Prefix + Item.Note);

    if Assigned(Item.Data) then
    begin
      Page := TResultPage.CreateFor(Self, Item);
      Page.Caption := 'Resultado ' + IntToStr(FResults.PageCount);
    end;
  end;
  FResults.ShowTabs := FResults.PageCount > 1;
  if FResults.PageCount > 0 then FResults.ActivePageIndex := 0;
  if aThread.Results.Count < FExecCount then
    AddMessage(Format('Execução interrompida: %d de %d instruções não foram executadas.',
      [FExecCount - aThread.Results.Count, FExecCount]));
  if aThread.Results.Count > 1 then
    AddMessage('Tempo total: ' + FormatElapsed(aThread.ElapsedNs));
end;

procedure TEditorTab.ReportError(aItem: TExecResult);
var
  Reg: TRegExpr;
  Line: Integer;
begin
  Line := 1;
  Reg := TRegExpr.Create;
  try
    { Ex.: "error at line 3", "LINE 3:" }
    Reg.Expression := '\bline\s+(\d+)';
    Reg.ModifierI := True;
    if Reg.Exec(aItem.ErrorMessage) then
      Line := StrToIntDef(Reg.Match[1], 1);
  finally
    Reg.Free;
  end;
  { A linha informada pelo banco é relativa à instrução. }
  Line := FExecLine + aItem.Line - 1 + Line - 1;
  if Line > FEditor.Lines.Count then
    Line := FExecLine + aItem.Line - 1;
  if (Line < 1) or (Line > FEditor.Lines.Count) then Exit;
  { Só destaca: selecionar a linha faria a próxima execução rodar apenas ela. }
  SetErrorLine(Line);
  if not FEditor.SelAvail then
    FEditor.CaretXY := Point(1, Line)
  else
    FEditor.EnsureCursorPosVisible;
end;

procedure TEditorTab.Cancel;
begin
  if FExporting then FExportCanceled := True;
  if not CanAbandon or FExporting then Exit;
  Inc(FCancelTries);
  FThread.Cancel;
  AddMessage('Cancelamento solicitado.');
  FCancelThread := TCancelThread.Create(FSession, @CancelDone);
  FCancelThread.Start;
end;

procedure TEditorTab.CancelDone(Sender: TObject);
var
  Error: String;
begin
  Error := TCancelThread(Sender).ErrorMessage;
  FCancelThread := nil;
  if (Error <> '') and Assigned(FThread) then
    AddMessage('O banco não aceitou o cancelamento: ' + Trim(Error));
  Changed;
end;

function TEditorTab.MustAbandon: Boolean;
begin
  Result := Running and not FExporting and ((FCancelTries > 0) or not TDBSession.SupportsCancel(FInfo.DBType));
end;

function TEditorTab.CanAbandon: Boolean;
begin
  Result := Running and not Assigned(FCancelThread);
end;

procedure TEditorTab.Abandon;
var
  AutoCommitWasOn: Boolean;
begin
  if not CanAbandon or FExporting then Exit;
  AutoCommitWasOn := FSession.AutoCommit;
  { A thread passa a ser dona da sessão antiga. }
  FThread.Abandon;
  FThread := nil;
  if not Assigned(FReloadPage) and not Assigned(FExportPage) then
    NotifyExecuted(hsCanceled, nil);
  FReloadPage := nil;
  FExportPage := nil;
  FSession := TDBSession.Create(FInfo);
  FSession.AutoCommit := AutoCommitWasOn;
  AddMessage('Execução abandonada. O comando pode continuar no banco até terminar; as alterações pendentes serão ' +
    'desfeitas. A próxima execução usará uma nova conexão.');
  Changed;
end;

procedure TEditorTab.Commit;
begin
  if Running then Exit;
  try
    if FSession.Transaction.Active then FSession.Transaction.Commit;
    AddMessage('As alterações foram aplicadas.');
  finally
    Changed;
  end;
end;

procedure TEditorTab.Rollback;
begin
  if Running then Exit;
  try
    if FSession.Transaction.Active then FSession.Transaction.Rollback;
    AddMessage('As alterações pendentes foram desfeitas.');
  finally
    Changed;
  end;
end;

procedure TEditorTab.Suspend;
begin
  if Running then Exit;
  FSession.Close;
  FSuspended := True;
  Changed;
end;

procedure TEditorTab.Reconnect(aInfo: TConnectionInfo);
var
  NewInfo: TConnectionInfo;
  AutoCommitWasOn: Boolean;
begin
  if Running then Exit;
  { Copiado antes: aInfo pode ser o próprio FInfo. }
  NewInfo := aInfo.Clone;
  AutoCommitWasOn := FSession.AutoCommit;
  FreeAndNil(FSession);
  FInfo.Free;
  FInfo := NewInfo;
  FSession := TDBSession.Create(FInfo);
  FSession.AutoCommit := AutoCommitWasOn;
  FSuspended := False;
  Changed;
end;

{ Documento }

procedure TEditorTab.LoadFromFile(const aFileName: String);
var
  Content: String;
  NewFormat: TTextFormat;
begin
  Content := LoadTextFile(aFileName, NewFormat);
  FEditor.Text := Content;
  FFormat := NewFormat;
  FFileName := aFileName;
  FEditor.Modified := False;
  FEditor.ClearUndo;
  SetErrorLine(-1);
  Changed;
end;

procedure TEditorTab.SaveToFile(const aFileName: String);
var
  OldEncoding: String;
begin
  OldEncoding := FFormat.Encoding;
  SaveTextFile(aFileName, FEditor.Text, FFormat);
  FFileName := aFileName;
  FEditor.Modified := False;
  FEditor.MarkTextAsSaved;
  if (OldEncoding <> '') and (FFormat.Encoding = '') then
    AddMessage('O arquivo foi gravado em UTF-8, pois o texto tem caracteres que não existem em ' + OldEncoding + '.');
  Changed;
end;

procedure TEditorTab.Recover(const aFileName, aText: String);
begin
  FFileName := aFileName;
  if (aFileName <> '') and FileExists(aFileName) then
    try
      { Recupera também a codificação original do arquivo. }
      LoadTextFile(aFileName, FFormat);
    except
      on E: Exception do LogError('Falha ao ler ' + aFileName + ': ' + E.Message);
    end;
  FEditor.Text := aText;
  FEditor.Modified := True;
  FNeedsBackup := True;
  Changed;
end;

procedure TEditorTab.ReplaceSelection(const aText: String);
begin
  FSelector.DiscardAutoSelection;
  FEditor.SelText := aText;
end;

procedure TEditorTab.InsertText(const aText: String; aCaret, aReplace: Integer);
var
  Start: TPoint;
  i, First: Integer;
begin
  FSelector.DiscardAutoSelection;
  FEditor.BeginUndoBlock;
  try
    if aReplace > 0 then
    begin
      Start := FEditor.LogicalCaretXY;
      FEditor.BlockBegin := Point(Start.X - aReplace, Start.Y);
      FEditor.BlockEnd := Start;
    end;
    Start := FEditor.LogicalCaretXY;
    if FEditor.SelAvail then Start := FEditor.BlockBegin;
    FEditor.SelText := aText;
    First := 1;
    for i := 1 to Min(aCaret - 1, Length(aText)) do
      if aText[i] = #10 then
      begin
        Inc(Start.Y);
        Start.X := 1;
        First := i + 1;
      end;
    FEditor.LogicalCaretXY := Point(Start.X + aCaret - First, Start.Y);
  finally
    FEditor.EndUndoBlock;
  end;
end;

procedure TEditorTab.ReplaceAllText(const aText: String);
begin
  { Mantém o desfazer, ao contrário de atribuir Text. }
  FEditor.BeginUndoBlock;
  try
    FEditor.SelectAll;
    FEditor.SelText := aText;
  finally
    FEditor.EndUndoBlock;
  end;
end;

end.
