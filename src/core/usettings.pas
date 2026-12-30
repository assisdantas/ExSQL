unit usettings;

{$mode ObjFPC}{$H+}

{ Preferências do usuário, em settings.ini na pasta de dados. }

interface

uses
  Classes;

const
  DEFAULT_MAX_ROWS = 1000;
  DEFAULT_MESSAGES_HEIGHT = 110;
  DEFAULT_RESULTS_SHARE = 50;

type
  TThemeMode = (tmSystem, tmLight, tmDark);

  TSettings = class
  private
    FShortCuts: TStringList;    // ação=atalho em texto; vazio = sem atalho
  public
    FontName: String;           // vazio = padrão do editor
    FontSize: Integer;          // 0 = padrão do editor
    MaxRows: Integer;           // linhas carregadas por resultado; 0 = todas
    AutoCommit: Boolean;        // valor inicial das novas abas
    WarnDestructive: Boolean;   // confirmar DROP, TRUNCATE e alterações sem WHERE
    KeepHistory: Boolean;       // registrar as execuções
    HistoryDays: Integer;       // exclui o que for mais antigo; 0 = nunca
    Theme: TThemeMode;          // vale ao abrir o ExSQL
    { Painéis da aba de edição. }
    MessagesHeight: Integer;    // em pixels de 96 ppp
    ShowMessages: Boolean;
    ResultsShare: Integer;      // porcentagem do espaço dividido com o editor
    ResultsBeside: Boolean;     // ao lado do editor; senão, abaixo
    constructor Create;
    destructor Destroy; override;
    procedure Load(const aFileName: String);
    procedure Save(const aFileName: String);
    function GetShortCut(const aAction, aDefault: String): String;
    procedure SetShortCut(const aAction, aValue: String);
    procedure ClearShortCuts;
  end;

implementation

uses
  SysUtils, IniFiles;

const
  THEME_KEYS: array[TThemeMode] of String = ('system', 'light', 'dark');

constructor TSettings.Create;
begin
  inherited Create;
  FShortCuts := TStringList.Create;
  MaxRows := DEFAULT_MAX_ROWS;
  KeepHistory := True;
  WarnDestructive := True;
  MessagesHeight := DEFAULT_MESSAGES_HEIGHT;
  ShowMessages := True;
  ResultsShare := DEFAULT_RESULTS_SHARE;
end;

destructor TSettings.Destroy;
begin
  FShortCuts.Free;
  inherited Destroy;
end;

procedure TSettings.Load(const aFileName: String);
var
  Ini: TIniFile;
  Mode: TThemeMode;
begin
  Ini := TIniFile.Create(aFileName);
  try
    FontName := Ini.ReadString('Editor', 'FontName', '');
    FontSize := Ini.ReadInteger('Editor', 'FontSize', 0);
    MaxRows := Ini.ReadInteger('Execution', 'MaxRows', DEFAULT_MAX_ROWS);
    if MaxRows < 0 then MaxRows := DEFAULT_MAX_ROWS;
    AutoCommit := Ini.ReadBool('Execution', 'AutoCommit', False);
    WarnDestructive := Ini.ReadBool('Execution', 'WarnDestructive', True);
    KeepHistory := Ini.ReadBool('History', 'Keep', True);
    HistoryDays := Ini.ReadInteger('History', 'Days', 0);
    if HistoryDays < 0 then HistoryDays := 0;
    Theme := tmSystem;
    for Mode in TThemeMode do
      if SameText(Ini.ReadString('Interface', 'Theme', ''), THEME_KEYS[Mode]) then Theme := Mode;
    MessagesHeight := Ini.ReadInteger('Panels', 'MessagesHeight', DEFAULT_MESSAGES_HEIGHT);
    if MessagesHeight < 40 then MessagesHeight := DEFAULT_MESSAGES_HEIGHT;
    ShowMessages := Ini.ReadBool('Panels', 'ShowMessages', True);
    ResultsShare := Ini.ReadInteger('Panels', 'ResultsShare', DEFAULT_RESULTS_SHARE);
    if (ResultsShare < 10) or (ResultsShare > 90) then ResultsShare := DEFAULT_RESULTS_SHARE;
    ResultsBeside := Ini.ReadBool('Panels', 'ResultsBeside', False);
    FShortCuts.Clear;
    Ini.ReadSectionValues('ShortCuts', FShortCuts);
  finally
    Ini.Free;
  end;
end;

procedure TSettings.Save(const aFileName: String);
var
  Ini: TIniFile;
  i: Integer;
begin
  Ini := TIniFile.Create(aFileName);
  try
    Ini.WriteString('Editor', 'FontName', FontName);
    Ini.WriteInteger('Editor', 'FontSize', FontSize);
    Ini.WriteInteger('Execution', 'MaxRows', MaxRows);
    Ini.WriteBool('Execution', 'AutoCommit', AutoCommit);
    Ini.WriteBool('Execution', 'WarnDestructive', WarnDestructive);
    Ini.WriteBool('History', 'Keep', KeepHistory);
    Ini.WriteInteger('History', 'Days', HistoryDays);
    Ini.WriteString('Interface', 'Theme', THEME_KEYS[Theme]);
    Ini.WriteInteger('Panels', 'MessagesHeight', MessagesHeight);
    Ini.WriteBool('Panels', 'ShowMessages', ShowMessages);
    Ini.WriteInteger('Panels', 'ResultsShare', ResultsShare);
    Ini.WriteBool('Panels', 'ResultsBeside', ResultsBeside);
    Ini.EraseSection('ShortCuts');
    for i := 0 to FShortCuts.Count - 1 do
      Ini.WriteString('ShortCuts', FShortCuts.Names[i], FShortCuts.ValueFromIndex[i]);
  finally
    Ini.Free;
  end;
end;

function TSettings.GetShortCut(const aAction, aDefault: String): String;
var
  i: Integer;
begin
  i := FShortCuts.IndexOfName(aAction);
  if i >= 0 then
    Result := FShortCuts.ValueFromIndex[i]
  else
    Result := aDefault;
end;

procedure TSettings.SetShortCut(const aAction, aValue: String);
var
  i: Integer;
begin
  { Values[] apagaria a entrada vazia, que significa "sem atalho". }
  i := FShortCuts.IndexOfName(aAction);
  if i >= 0 then FShortCuts.Delete(i);
  FShortCuts.Add(aAction + '=' + aValue);
end;

procedure TSettings.ClearShortCuts;
begin
  FShortCuts.Clear;
end;

end.
