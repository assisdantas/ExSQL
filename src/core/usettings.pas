unit usettings;

{$mode ObjFPC}{$H+}

{ Preferências do usuário, em settings.ini na pasta de dados. }

interface

uses
  Classes;

const
  DEFAULT_MAX_ROWS = 1000;

type
  TSettings = class
  private
    FShortCuts: TStringList;    // ação=atalho em texto; vazio = sem atalho
  public
    FontName: String;           // vazio = padrão do editor
    FontSize: Integer;          // 0 = padrão do editor
    MaxRows: Integer;           // linhas carregadas por resultado; 0 = todas
    AutoCommit: Boolean;        // valor inicial das novas abas
    KeepHistory: Boolean;       // registrar as execuções
    HistoryDays: Integer;       // exclui o que for mais antigo; 0 = nunca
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
  IniFiles;

constructor TSettings.Create;
begin
  inherited Create;
  FShortCuts := TStringList.Create;
  MaxRows := DEFAULT_MAX_ROWS;
  KeepHistory := True;
end;

destructor TSettings.Destroy;
begin
  FShortCuts.Free;
  inherited Destroy;
end;

procedure TSettings.Load(const aFileName: String);
var
  Ini: TIniFile;
begin
  Ini := TIniFile.Create(aFileName);
  try
    FontName := Ini.ReadString('Editor', 'FontName', '');
    FontSize := Ini.ReadInteger('Editor', 'FontSize', 0);
    MaxRows := Ini.ReadInteger('Execution', 'MaxRows', DEFAULT_MAX_ROWS);
    if MaxRows < 0 then MaxRows := DEFAULT_MAX_ROWS;
    AutoCommit := Ini.ReadBool('Execution', 'AutoCommit', False);
    KeepHistory := Ini.ReadBool('History', 'Keep', True);
    HistoryDays := Ini.ReadInteger('History', 'Days', 0);
    if HistoryDays < 0 then HistoryDays := 0;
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
    Ini.WriteBool('History', 'Keep', KeepHistory);
    Ini.WriteInteger('History', 'Days', HistoryDays);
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
