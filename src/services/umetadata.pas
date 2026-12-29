unit umetadata;

{$mode ObjFPC}{$H+}

{ Tabelas e colunas de uma conexão, lidas em segundo plano por uma sessão própria
  e guardadas em memória. Serve à árvore e ao autocompletar. }

interface

uses
  Classes, SysUtils, SyncObjs, DB, udbtypes, udbsession;

type
  TMetadataState = (msConnecting, msConnected, msFailed);

  TMetadataService = class;

  { aTable vazio indica mudança de estado ou na lista de tabelas. }
  TMetadataEvent = procedure(aService: TMetadataService; const aTable: String) of object;

  { Os métodos públicos são para a thread principal, onde os eventos também
    são chamados. }
  TMetadataService = class(TThread)
  private
    FInfo: TConnectionInfo;
    FSession: TDBSession;
    FState: TMetadataState;
    FErrorMessage: String;
    FOnChanged: TMetadataEvent;
    FTables: TStringList;
    FColumns: TStringList;       // tabela -> TStringList de "nome=tipo"
    FRequested: TStringList;     // colunas já pedidas
    FLock: TCriticalSection;
    FQueue: TStringList;
    FWake: TEvent;
    FLoadedTable: String;
    FLoadedItems: TStringList;
    FLoadError: String;
    procedure ReadTables;
    procedure ReadColumns(const aTable: String);
    procedure PublishTables;
    procedure PublishColumns;
    procedure PublishFailure;
    procedure Enqueue(const aJob: String);
    function Dequeue(out aJob: String): Boolean;
  protected
    procedure Execute; override;
  public
    constructor Create(aInfo: TConnectionInfo; aOnChanged: TMetadataEvent);
    destructor Destroy; override;
    { Encerra sem esperar pelo banco. A thread libera a si mesma. }
    procedure Shutdown;
    procedure Refresh;
    { Pede as colunas uma única vez; OnChanged avisa quando chegarem. }
    procedure RequestColumns(const aTable: String);
    { Lista "nome=tipo", ou nil se ainda não foi carregada. }
    function Columns(const aTable: String): TStrings;
    { Nome exato no catálogo, sem diferenciar maiúsculas; '' se não existir. }
    function FindTable(const aName: String): String;
    property Info: TConnectionInfo read FInfo;
    property Tables: TStringList read FTables;
    property State: TMetadataState read FState;
    property ErrorMessage: String read FErrorMessage;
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
function FriendlyFieldTypeName(aType: TFieldType): String;

implementation

uses
  SQLDB, TypInfo, uconnfactory, ulog;

const
  JOB_TABLES = #1;

var
  RunningCount: LongInt = 0;

function RunningMetadataServices: Integer;
begin
  Result := InterlockedExchangeAdd(RunningCount, 0);
end;

function FriendlyFieldTypeName(aType: TFieldType): String;
begin
  Result := GetEnumName(TypeInfo(TFieldType), Ord(aType));
  if LowerCase(Copy(Result, 1, 2)) = 'ft' then
    Delete(Result, 1, 2);
end;

{ TMetadataService }

constructor TMetadataService.Create(aInfo: TConnectionInfo; aOnChanged: TMetadataEvent);
begin
  inherited Create(True);
  FreeOnTerminate := True;
  InterlockedIncrement(RunningCount);
  FInfo := aInfo.Clone;
  FOnChanged := aOnChanged;
  FTables := TStringList.Create;
  FTables.Duplicates := dupAccept;
  { A busca ignora maiúsculas e exige a lista ordenada. }
  FTables.Sorted := True;
  FColumns := TStringList.Create;
  FColumns.OwnsObjects := True;
  FColumns.CaseSensitive := True;
  FRequested := TStringList.Create;
  FRequested.CaseSensitive := True;
  FQueue := TStringList.Create;
  FLock := TCriticalSection.Create;
  FWake := TEvent.Create(nil, False, False, '');
  Enqueue(JOB_TABLES);
end;

destructor TMetadataService.Destroy;
begin
  FLoadedItems.Free;
  FWake.Free;
  FLock.Free;
  FQueue.Free;
  FRequested.Free;
  FColumns.Free;
  FTables.Free;
  FInfo.Free;
  InterlockedDecrement(RunningCount);
  inherited Destroy;
end;

procedure TMetadataService.Shutdown;
begin
  FOnChanged := nil;
  Terminate;
  FWake.SetEvent;
end;

procedure TMetadataService.Enqueue(const aJob: String);
begin
  FLock.Enter;
  try
    FQueue.Add(aJob);
  finally
    FLock.Leave;
  end;
  FWake.SetEvent;
end;

function TMetadataService.Dequeue(out aJob: String): Boolean;
begin
  aJob := '';
  FLock.Enter;
  try
    Result := FQueue.Count > 0;
    if Result then
    begin
      aJob := FQueue[0];
      FQueue.Delete(0);
    end;
  finally
    FLock.Leave;
  end;
end;

procedure TMetadataService.Refresh;
begin
  FRequested.Clear;
  FColumns.Clear;
  Enqueue(JOB_TABLES);
end;

procedure TMetadataService.RequestColumns(const aTable: String);
begin
  if (aTable = '') or (FState <> msConnected) or (FRequested.IndexOf(aTable) >= 0) then Exit;
  FRequested.Add(aTable);
  Enqueue(aTable);
end;

function TMetadataService.Columns(const aTable: String): TStrings;
var
  i: Integer;
begin
  i := FColumns.IndexOf(aTable);
  if i >= 0 then
    Result := TStrings(FColumns.Objects[i])
  else
    Result := nil;
end;

function TMetadataService.FindTable(const aName: String): String;
var
  i: Integer;
begin
  Result := '';
  if FTables.Find(aName, i) then
    Result := FTables[i];
end;

procedure TMetadataService.PublishTables;
begin
  if Terminated then Exit;
  FState := msConnected;
  FTables.Clear;
  FTables.AddStrings(FLoadedItems);
  if Assigned(FOnChanged) then FOnChanged(Self, '');
end;

procedure TMetadataService.PublishColumns;
var
  i: Integer;
begin
  if Terminated then Exit;
  if FLoadError <> '' then
    LogError('Falha ao carregar colunas da tabela ' + FLoadedTable + ': ' + FLoadError);
  i := FColumns.IndexOf(FLoadedTable);
  if i >= 0 then FColumns.Delete(i);
  { Em caso de falha fica a lista vazia, para a árvore não aguardar para sempre. }
  FColumns.AddObject(FLoadedTable, FLoadedItems);
  FLoadedItems := nil;
  if Assigned(FOnChanged) then FOnChanged(Self, FLoadedTable);
end;

procedure TMetadataService.PublishFailure;
begin
  if Terminated then Exit;
  FState := msFailed;
  if Assigned(FOnChanged) then FOnChanged(Self, '');
end;

procedure TMetadataService.ReadTables;
begin
  FreeAndNil(FLoadedItems);
  FLoadedItems := TStringList.Create;
  FSession.Connection.GetTableNames(FLoadedItems, False);
end;

procedure TMetadataService.ReadColumns(const aTable: String);
var
  Query: TSQLQuery;
  i: Integer;
begin
  FreeAndNil(FLoadedItems);
  FLoadedItems := TStringList.Create;
  FLoadedTable := aTable;
  FLoadError := '';
  Query := TSQLQuery.Create(nil);
  try
    Query.DataBase := FSession.Connection;
    Query.Transaction := FSession.Transaction;
    { Dispensa a consulta de chaves, que alguns drivers ODBC não oferecem. }
    Query.ParseSQL := False;
    { Todos os bancos suportados aceitam esta forma de obter só os metadados. }
    Query.SQL.Text := 'SELECT * FROM ' + QuoteIdentifier(FInfo.DBType, aTable) + ' WHERE 1=0';
    try
      Query.Open;
      for i := 0 to Query.FieldCount - 1 do
        FLoadedItems.Add(Query.Fields[i].FieldName + '=' + FriendlyFieldTypeName(Query.Fields[i].DataType));
    except
      on E: Exception do FLoadError := E.Message;
    end;
  finally
    Query.Free;
  end;
end;

procedure TMetadataService.Execute;
var
  Job: String;
begin
  try
    FSession := TDBSession.Create(FInfo);
    try
      while not Terminated do
      begin
        if not Dequeue(Job) then
        begin
          FWake.WaitFor(INFINITE);
          Continue;
        end;
        FSession.Open;
        if Job = JOB_TABLES then
          ReadTables
        else
          ReadColumns(Job);
        { Nenhuma transação fica aberta entre leituras. }
        if FSession.Transaction.Active then FSession.Transaction.Rollback;
        if Job = JOB_TABLES then
          Synchronize(@PublishTables)
        else
          Synchronize(@PublishColumns);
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
