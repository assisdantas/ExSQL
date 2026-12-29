unit urecovery;

{$mode ObjFPC}{$H+}

{ Cópias de segurança dos documentos não salvos. Cada execução do ExSQL usa uma
  pasta com um arquivo bloqueado; pastas sem bloqueio são de execuções que
  terminaram de forma inesperada. }

interface

uses
  Classes, Contnrs;

type
  TRecoveredDocument = class
  public
    CodConn: Integer;
    FileName: String;     // vazio se nunca foi salvo
    Text: String;
  end;

  TRecoveryStore = class
  private
    FBaseDir, FDir: String;
    FLock: TFileStream;
    FNextId: Integer;
  public
    constructor Create(const aBaseDir: String);
    { Encerramento normal: apaga as cópias desta execução. }
    destructor Destroy; override;
    function NewId: Integer;
    procedure Store(aId, aCodConn: Integer; const aFileName, aText: String);
    procedure Discard(aId: Integer);
    { Documentos de execuções interrompidas; o chamador é dono da lista. As
      cópias são mantidas até DiscardOrphans. }
    function LoadOrphans: TObjectList;
    procedure DiscardOrphans;
    { Apaga as cópias desta execução já no encerramento. }
    procedure Clear;
  end;

implementation

uses
  SysUtils, IniFiles, ulog;

const
  LOCK_FILE = 'lock';

procedure WriteText(const aFileName, aText: String);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(aFileName, fmCreate);
  try
    if aText <> '' then
      Stream.WriteBuffer(aText[1], Length(aText));
  finally
    Stream.Free;
  end;
end;

function ReadText(const aFileName: String): String;
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(aFileName, fmOpenRead or fmShareDenyNone);
  try
    Result := '';
    SetLength(Result, Stream.Size);
    if Result <> '' then
      Stream.ReadBuffer(Result[1], Length(Result));
  finally
    Stream.Free;
  end;
end;

procedure ListFiles(const aMask: String; aAttr: Integer; aList: TStrings);
var
  Search: TSearchRec;
begin
  if FindFirst(aMask, aAttr, Search) = 0 then
    repeat
      if (Search.Name <> '.') and (Search.Name <> '..') then
        aList.Add(Search.Name);
    until FindNext(Search) <> 0;
  FindClose(Search);
end;

{ Só remove os arquivos criados por esta unidade. }
procedure DeleteStoreDir(const aDir: String);
var
  Files: TStringList;
  i: Integer;
begin
  Files := TStringList.Create;
  try
    ListFiles(aDir + '*.sql', faAnyFile, Files);
    ListFiles(aDir + '*.ini', faAnyFile, Files);
    ListFiles(aDir + LOCK_FILE, faAnyFile, Files);
    for i := 0 to Files.Count - 1 do
      DeleteFile(aDir + Files[i]);
    RemoveDir(ExcludeTrailingPathDelimiter(aDir));
  finally
    Files.Free;
  end;
end;

{ Uma pasta sem bloqueio não pertence a nenhuma execução em andamento. }
function IsOrphan(const aDir: String): Boolean;
var
  Lock: TFileStream;
begin
  if not FileExists(aDir + LOCK_FILE) then Exit(False);
  try
    Lock := TFileStream.Create(aDir + LOCK_FILE, fmOpenReadWrite or fmShareExclusive);
    Lock.Free;
    Result := True;
  except
    Result := False;
  end;
end;

procedure ListOrphans(const aBaseDir: String; aList: TStrings);
var
  i: Integer;
begin
  ListFiles(aBaseDir + '*', faDirectory, aList);
  for i := aList.Count - 1 downto 0 do
  begin
    aList[i] := IncludeTrailingPathDelimiter(aBaseDir + aList[i]);
    if not IsOrphan(aList[i]) then
      aList.Delete(i);
  end;
end;

constructor TRecoveryStore.Create(const aBaseDir: String);
var
  Id: TGUID;
begin
  inherited Create;
  FBaseDir := IncludeTrailingPathDelimiter(aBaseDir);
  CreateGUID(Id);
  FDir := FBaseDir + Copy(GUIDToString(Id), 2, 36) + PathDelim;
  if not ForceDirectories(FDir) then
    raise Exception.Create('Não foi possível criar a pasta "' + FDir + '".');
  FLock := TFileStream.Create(FDir + LOCK_FILE, fmCreate or fmShareExclusive);
end;

destructor TRecoveryStore.Destroy;
begin
  Clear;
  inherited Destroy;
end;

procedure TRecoveryStore.Clear;
begin
  FreeAndNil(FLock);
  if FDir <> '' then DeleteStoreDir(FDir);
  FDir := '';
end;

function TRecoveryStore.NewId: Integer;
begin
  Inc(FNextId);
  Result := FNextId;
end;

procedure TRecoveryStore.Store(aId, aCodConn: Integer; const aFileName, aText: String);
var
  Ini: TIniFile;
  Base: String;
begin
  if FDir = '' then Exit;
  Base := FDir + IntToStr(aId);
  try
    { Grava ao lado e troca, para nunca restar uma cópia pela metade. }
    WriteText(Base + '.tmp.sql', aText);
    DeleteFile(Base + '.sql');
    if not RenameFile(Base + '.tmp.sql', Base + '.sql') then
      raise Exception.Create('não foi possível renomear o arquivo');
    Ini := TIniFile.Create(Base + '.ini');
    try
      Ini.WriteInteger('Document', 'Connection', aCodConn);
      Ini.WriteString('Document', 'FileName', aFileName);
    finally
      Ini.Free;
    end;
  except
    on E: Exception do
      LogError('Falha ao gravar a cópia de recuperação: ' + E.Message);
  end;
end;

procedure TRecoveryStore.Discard(aId: Integer);
begin
  if FDir = '' then Exit;
  DeleteFile(FDir + IntToStr(aId) + '.sql');
  DeleteFile(FDir + IntToStr(aId) + '.ini');
end;

function TRecoveryStore.LoadOrphans: TObjectList;
var
  Dirs, Files: TStringList;
  i, j: Integer;
  Item: TRecoveredDocument;
  Ini: TIniFile;
begin
  Result := TObjectList.Create(True);
  Dirs := TStringList.Create;
  Files := TStringList.Create;
  try
    ListOrphans(FBaseDir, Dirs);
    for i := 0 to Dirs.Count - 1 do
    begin
      Files.Clear;
      ListFiles(Dirs[i] + '*.sql', faAnyFile, Files);
      for j := 0 to Files.Count - 1 do
      begin
        Item := TRecoveredDocument.Create;
        Result.Add(Item);
        Item.Text := ReadText(Dirs[i] + Files[j]);
        Ini := TIniFile.Create(Dirs[i] + ChangeFileExt(Files[j], '.ini'));
        try
          Item.CodConn := Ini.ReadInteger('Document', 'Connection', 0);
          Item.FileName := Ini.ReadString('Document', 'FileName', '');
        finally
          Ini.Free;
        end;
      end;
    end;
  finally
    Files.Free;
    Dirs.Free;
  end;
end;

procedure TRecoveryStore.DiscardOrphans;
var
  Dirs: TStringList;
  i: Integer;
begin
  Dirs := TStringList.Create;
  try
    ListOrphans(FBaseDir, Dirs);
    for i := 0 to Dirs.Count - 1 do
      DeleteStoreDir(Dirs[i]);
  finally
    Dirs.Free;
  end;
end;

end.
