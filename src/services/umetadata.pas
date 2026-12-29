unit umetadata;

{$mode ObjFPC}{$H+}

{ Objetos de uma conexão, lidos em segundo plano por uma sessão própria e
  guardados em memória. Serve à árvore e ao autocompletar. }

interface

uses
  Classes, SysUtils, SyncObjs, Contnrs, udbtypes, udbsession, ucatalog;

type
  TMetadataState = (msConnecting, msConnected, msFailed);

  TMetadataService = class;

  { aKey identifica a lista que chegou, como em TMetadataService.ListKey. Vazio
    indica mudança de estado ou que tudo foi relido. }
  TMetadataEvent = procedure(aService: TMetadataService; const aKey: String) of object;
  { Script pronto, ou o motivo de não ter sido gerado. }
  TScriptEvent = procedure(aService: TMetadataService; aScript: TScriptKind; const aText, aError: String) of object;

  { Os métodos públicos são para a thread principal, onde os eventos também
    são chamados. }
  TMetadataService = class(TThread)
  private type
    TJob = class
      Key: String;
      Generation: Integer;
      Kind: TCatalogKind;       // ckNone abre a conexão ou relê tudo
      Schema, Parent: String;
      Item: TCatalogItem;       // preenchido ao gerar script
      Script: TScriptKind;
      Error, Text: String;
      List, Schemas: TObjectList;
      destructor Destroy; override;
    end;
  private
    FInfo: TConnectionInfo;
    FSession: TDBSession;
    FState: TMetadataState;
    FErrorMessage: String;
    FOnChanged: TMetadataEvent;
    FOnScript: TScriptEvent;
    FDefaultSchema: String;
    FLists: TStringList;          // chave -> TObjectList de TCatalogItem
    FErrors: TStringList;         // chave#30mensagem
    FRequested: TStringList;
    { Descarta respostas pedidas antes de uma atualização. }
    FGeneration: Integer;
    FLock: TCriticalSection;
    FQueue: TObjectList;
    FWake: TEvent;
    FCurrent: TJob;
    procedure Enqueue(aJob: TJob);
    function Dequeue: TJob;
    procedure RunJob(aJob: TJob);
    procedure LoadBase(aJob: TJob);
    procedure PublishJob;
    procedure PublishFailure;
    procedure StoreList(const aKey: String; aList: TObjectList);
    procedure Forget(const aKey: String);
  protected
    procedure Execute; override;
  public
    constructor Create(aInfo: TConnectionInfo; aOnChanged: TMetadataEvent);
    destructor Destroy; override;
    { Encerra sem esperar pelo banco. A thread libera a si mesma. }
    procedure Shutdown;
    { Relê tudo; as listas atuais continuam disponíveis até a resposta. }
    procedure Refresh;
    { Relê uma lista. }
    procedure RefreshList(aKind: TCatalogKind; const aSchema, aParent: String);
    class function ListKey(aKind: TCatalogKind; const aSchema, aParent: String): String;
    { Lista de TCatalogItem já carregada, ou nil. }
    function Items(aKind: TCatalogKind; const aSchema, aParent: String): TObjectList;
    { Motivo de uma lista ter chegado vazia; '' se não houve erro. }
    function ListError(aKind: TCatalogKind; const aSchema, aParent: String): String;
    { Pede uma lista uma única vez; OnChanged avisa quando chegar. }
    procedure Request(aKind: TCatalogKind; const aSchema, aParent: String);
    procedure RequestScript(aItem: TCatalogItem; aScript: TScriptKind);
    { Tabela ou view, sem diferenciar maiúsculas; nil se não existir ou se o
      schema ainda não tiver sido lido. aSchema vazio usa o padrão. }
    function FindRelation(const aSchema, aName: String): TCatalogItem;
    { Nome exato do schema; '' se não existir. }
    function FindSchema(const aName: String): String;
    property Info: TConnectionInfo read FInfo;
    property DefaultSchema: String read FDefaultSchema;
    property State: TMetadataState read FState;
    property ErrorMessage: String read FErrorMessage;
    property OnScript: TScriptEvent read FOnScript write FOnScript;
  end;

  { Conexões abertas, identificadas pelo código do cadastro. }
  TConnectionManager = class
  private
    FServices: TFPList;
    FOnChanged: TMetadataEvent;
    function GetCount: Integer;
    function GetService(aIndex: Integer): TMetadataService;
  public
    constructor Create(aOnChanged: TMetadataEvent);
    destructor Destroy; override;
    function Connect(aInfo: TConnectionInfo): TMetadataService;
    procedure Disconnect(aCodConn: Integer);
    procedure DisconnectAll;
    function Find(aCodConn: Integer): TMetadataService;
    function IsConnected(aCodConn: Integer): Boolean;
    property Count: Integer read GetCount;
    property Services[aIndex: Integer]: TMetadataService read GetService;
  end;

{ Quantidade de serviços ainda em execução; usado para encerrar com segurança. }
function RunningMetadataServices: Integer;

implementation

uses
  ulog;

var
  RunningCount: LongInt = 0;

function RunningMetadataServices: Integer;
begin
  Result := InterlockedExchangeAdd(RunningCount, 0);
end;

destructor TMetadataService.TJob.Destroy;
begin
  Item.Free;
  List.Free;
  Schemas.Free;
  inherited Destroy;
end;

{ TMetadataService }

constructor TMetadataService.Create(aInfo: TConnectionInfo; aOnChanged: TMetadataEvent);
begin
  inherited Create(True);
  FreeOnTerminate := True;
  InterlockedIncrement(RunningCount);
  FInfo := aInfo.Clone;
  FOnChanged := aOnChanged;
  FLists := TStringList.Create;
  FLists.OwnsObjects := True;
  FLists.CaseSensitive := True;
  FLists.UseLocale := False;
  FLists.Sorted := True;
  FErrors := TStringList.Create;
  FErrors.CaseSensitive := True;
  { Nomes de objetos podem conter "=". }
  FErrors.NameValueSeparator := #30;
  FRequested := TStringList.Create;
  FRequested.CaseSensitive := True;
  FQueue := TObjectList.Create(False);
  FLock := TCriticalSection.Create;
  FWake := TEvent.Create(nil, False, False, '');
  Enqueue(TJob.Create);
end;

destructor TMetadataService.Destroy;
begin
  FWake.Free;
  FLock.Free;
  if Assigned(FQueue) then FQueue.OwnsObjects := True;
  FQueue.Free;
  FRequested.Free;
  FErrors.Free;
  FLists.Free;
  FInfo.Free;
  InterlockedDecrement(RunningCount);
  inherited Destroy;
end;

procedure TMetadataService.Shutdown;
begin
  FOnChanged := nil;
  FOnScript := nil;
  Terminate;
  FWake.SetEvent;
end;

procedure TMetadataService.Enqueue(aJob: TJob);
begin
  aJob.Generation := FGeneration;
  FLock.Enter;
  try
    FQueue.Add(aJob);
  finally
    FLock.Leave;
  end;
  FWake.SetEvent;
end;

function TMetadataService.Dequeue: TJob;
begin
  Result := nil;
  FLock.Enter;
  try
    if FQueue.Count = 0 then Exit;
    Result := TJob(FQueue[0]);
    FQueue.Delete(0);
  finally
    FLock.Leave;
  end;
end;

class function TMetadataService.ListKey(aKind: TCatalogKind; const aSchema, aParent: String): String;
begin
  Result := IntToStr(Ord(aKind)) + #31 + aSchema + #31 + aParent;
end;

procedure TMetadataService.Refresh;
begin
  if FState <> msConnected then Exit;
  Inc(FGeneration);
  FRequested.Clear;
  Enqueue(TJob.Create);
end;

procedure TMetadataService.Forget(const aKey: String);
var
  i: Integer;
begin
  i := FLists.IndexOf(aKey);
  if i >= 0 then FLists.Delete(i);
  i := FErrors.IndexOfName(aKey);
  if i >= 0 then FErrors.Delete(i);
end;

procedure TMetadataService.RefreshList(aKind: TCatalogKind; const aSchema, aParent: String);
var
  i: Integer;
begin
  Forget(ListKey(aKind, aSchema, aParent));
  i := FRequested.IndexOf(ListKey(aKind, aSchema, aParent));
  if i >= 0 then FRequested.Delete(i);
  Request(aKind, aSchema, aParent);
end;

procedure TMetadataService.Request(aKind: TCatalogKind; const aSchema, aParent: String);
var
  Job: TJob;
begin
  if (FState <> msConnected) or (FRequested.IndexOf(ListKey(aKind, aSchema, aParent)) >= 0) then Exit;
  Job := TJob.Create;
  Job.Key := ListKey(aKind, aSchema, aParent);
  Job.Kind := aKind;
  Job.Schema := aSchema;
  Job.Parent := aParent;
  FRequested.Add(Job.Key);
  Enqueue(Job);
end;

procedure TMetadataService.RequestScript(aItem: TCatalogItem; aScript: TScriptKind);
var
  Job: TJob;
begin
  if FState <> msConnected then Exit;
  Job := TJob.Create;
  Job.Item := aItem.Clone;
  Job.Script := aScript;
  Enqueue(Job);
end;

function TMetadataService.Items(aKind: TCatalogKind; const aSchema, aParent: String): TObjectList;
var
  i: Integer;
begin
  Result := nil;
  i := FLists.IndexOf(ListKey(aKind, aSchema, aParent));
  if i >= 0 then Result := TObjectList(FLists.Objects[i]);
end;

function TMetadataService.ListError(aKind: TCatalogKind; const aSchema, aParent: String): String;
begin
  Result := FErrors.Values[ListKey(aKind, aSchema, aParent)];
end;

function TMetadataService.FindSchema(const aName: String): String;
var
  List: TObjectList;
  i: Integer;
begin
  Result := '';
  List := Items(ckSchema, '', '');
  if Assigned(List) then
    for i := 0 to List.Count - 1 do
      if SameText(TCatalogItem(List[i]).Name, aName) then
        Exit(TCatalogItem(List[i]).Name);
end;

function TMetadataService.FindRelation(const aSchema, aName: String): TCatalogItem;
var
  List: TObjectList;
  i: Integer;
begin
  Result := nil;
  if aSchema = '' then
    List := Items(ckRelation, FDefaultSchema, '')
  else
    List := Items(ckRelation, aSchema, '');
  if not Assigned(List) then Exit;
  for i := 0 to List.Count - 1 do
    if TCatalogItem(List[i]).Name = aName then
      Exit(TCatalogItem(List[i]))
    else if not Assigned(Result) and SameText(TCatalogItem(List[i]).Name, aName) then
      Result := TCatalogItem(List[i]);
end;

{ ---- Na thread }

{ Schema padrão, lista de schemas e tabelas do schema padrão. Só a falta de
  conexão impede o uso; o resto tem alternativa ou aparece vazio. }
procedure TMetadataService.LoadBase(aJob: TJob);
begin
  try
    aJob.Schema := LoadDefaultSchema(FSession);
    if HasSchemas(FInfo.DBType) then
      aJob.Schemas := LoadCatalog(FSession, ckSchema, '', '');
    aJob.List := LoadCatalog(FSession, ckRelation, aJob.Schema, '');
  except
    on E: Exception do
    begin
      aJob.Error := E.Message;
      try
        aJob.List := LoadDriverRelations(FSession);
      except
        { O primeiro erro já explica o problema. }
      end;
    end;
  end;
end;

procedure TMetadataService.RunJob(aJob: TJob);
begin
  try
    if Assigned(aJob.Item) then
      aJob.Text := BuildScript(FSession, aJob.Item, aJob.Script, FDefaultSchema)
    else if aJob.Kind = ckNone then
      LoadBase(aJob)
    else
      aJob.List := LoadCatalog(FSession, aJob.Kind, aJob.Schema, aJob.Parent);
  except
    on E: Exception do
      aJob.Error := E.Message;
  end;
  { Nenhuma transação fica aberta entre leituras. Depois de um erro a conexão
    pode ter caído, e a próxima leitura abre outra. }
  if aJob.Error <> '' then
    FSession.Close
  else if FSession.Transaction.Active then
    FSession.Transaction.Rollback;
end;

{ No SQL Server, ler o catálogo espera por alterações pendentes de outras
  sessões, inclusive das abas do ExSQL. A leitura sem bloqueio evita a maior
  parte das esperas; o limite cobre o restante. }
procedure LimitLockWait(aSession: TDBSession);
begin
  if aSession.DBType = dbMSSQL then
    aSession.Connection.ExecuteDirect('SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED; SET LOCK_TIMEOUT 5000');
end;

procedure TMetadataService.Execute;
begin
  try
    FSession := TDBSession.Create(FInfo);
    try
      while not Terminated do
      begin
        FCurrent := Dequeue;
        if not Assigned(FCurrent) then
        begin
          FWake.WaitFor(INFINITE);
          Continue;
        end;
        try
          FSession.Open;
          LimitLockWait(FSession);
          RunJob(FCurrent);
          Synchronize(@PublishJob);
        finally
          FreeAndNil(FCurrent);
        end;
      end;
    finally
      FSession.Free;
    end;
  except
    on E: Exception do
    begin
      FErrorMessage := E.Message;
      Synchronize(@PublishFailure);
    end;
  end;
end;

{ ---- Na thread principal }

procedure TMetadataService.StoreList(const aKey: String; aList: TObjectList);
begin
  Forget(aKey);
  if not Assigned(aList) then aList := TObjectList.Create(True);
  FLists.AddObject(aKey, aList);
end;

function OneLine(const aText: String): String;
begin
  Result := StringReplace(AdjustLineBreaks(Trim(aText), tlbsLF), #10, ' ', [rfReplaceAll]);
end;

procedure TMetadataService.PublishJob;
begin
  if Terminated then Exit;
  if FCurrent.Error <> '' then
    LogError('Falha ao ler objetos de ' + FInfo.aName + ': ' + FCurrent.Error);

  if Assigned(FCurrent.Item) then
  begin
    if Assigned(FOnScript) then FOnScript(Self, FCurrent.Script, FCurrent.Text, FCurrent.Error);
    Exit;
  end;
  if FCurrent.Generation <> FGeneration then Exit;

  if FCurrent.Kind = ckNone then
  begin
    FState := msConnected;
    FLists.Clear;
    FErrors.Clear;
    FDefaultSchema := FCurrent.Schema;
    if HasSchemas(FInfo.DBType) then
    begin
      StoreList(ListKey(ckSchema, '', ''), FCurrent.Schemas);
      FCurrent.Schemas := nil;
      if FCurrent.Error <> '' then
        FErrors.Add(ListKey(ckSchema, '', '') + #30 + OneLine(FCurrent.Error));
    end;
    FCurrent.Key := ListKey(ckRelation, FDefaultSchema, '');
    FRequested.Add(FCurrent.Key);
    StoreList(FCurrent.Key, FCurrent.List);
    FCurrent.List := nil;
    if Assigned(FOnChanged) then FOnChanged(Self, '');
    Exit;
  end;

  StoreList(FCurrent.Key, FCurrent.List);
  FCurrent.List := nil;
  if FCurrent.Error <> '' then
    FErrors.Add(FCurrent.Key + #30 + OneLine(FCurrent.Error));
  if Assigned(FOnChanged) then FOnChanged(Self, FCurrent.Key);
end;

procedure TMetadataService.PublishFailure;
begin
  if Terminated then Exit;
  FState := msFailed;
  if Assigned(FOnChanged) then FOnChanged(Self, '');
end;

{ TConnectionManager }

constructor TConnectionManager.Create(aOnChanged: TMetadataEvent);
begin
  inherited Create;
  FServices := TFPList.Create;
  FOnChanged := aOnChanged;
end;

destructor TConnectionManager.Destroy;
begin
  DisconnectAll;
  FServices.Free;
  inherited Destroy;
end;

function TConnectionManager.GetCount: Integer;
begin
  Result := FServices.Count;
end;

function TConnectionManager.GetService(aIndex: Integer): TMetadataService;
begin
  Result := TMetadataService(FServices[aIndex]);
end;

function TConnectionManager.Find(aCodConn: Integer): TMetadataService;
var
  i: Integer;
begin
  for i := 0 to FServices.Count - 1 do
    if Services[i].Info.aCodConn = aCodConn then
      Exit(Services[i]);
  Result := nil;
end;

function TConnectionManager.IsConnected(aCodConn: Integer): Boolean;
var
  Service: TMetadataService;
begin
  Service := Find(aCodConn);
  Result := Assigned(Service) and (Service.State = msConnected);
end;

function TConnectionManager.Connect(aInfo: TConnectionInfo): TMetadataService;
begin
  Result := Find(aInfo.aCodConn);
  if Assigned(Result) then Exit;
  Result := TMetadataService.Create(aInfo, FOnChanged);
  FServices.Add(Result);
  Result.Start;
end;

procedure TConnectionManager.Disconnect(aCodConn: Integer);
var
  Service: TMetadataService;
begin
  Service := Find(aCodConn);
  if not Assigned(Service) then Exit;
  FServices.Remove(Service);
  Service.Shutdown;
end;

procedure TConnectionManager.DisconnectAll;
begin
  while FServices.Count > 0 do
    Disconnect(Services[0].Info.aCodConn);
end;

end.
