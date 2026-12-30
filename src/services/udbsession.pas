unit udbsession;

{$mode ObjFPC}{$H+}

{ Sessão de banco de dados: uma conexão física com sua transação. Cada aba tem a
  sua. Fora RequestCancel, os métodos devem ser usados por uma thread de cada vez. }

interface

uses
  Classes, SysUtils, SyncObjs, SQLDB, udbtypes;

type
  { Distingue transação apenas aberta por leitura, que pode ser reiniciada sem
    perda, de trabalho a confirmar ou desfazer. }
  TTabTransaction = class(TSQLTransaction)
  private
    FPendingWork: Boolean;
    function GetHasPendingWork: Boolean;
  public
    procedure StartTransaction; override;
    procedure Commit; override;
    procedure Rollback; override;
    { Mantém a transação com trabalho pendente; nos demais casos, inicia outra
      para que a leitura enxergue os dados atuais. }
    procedure BeginWork(aMayWrite: Boolean);
    property HasPendingWork: Boolean read GetHasPendingWork;
  end;

  TDBSession = class
  private
    FInfo: TConnectionInfo;
    FConnection: TSQLConnection;
    FTransaction: TTabTransaction;
    FAutoCommit: Boolean;
    { Protege os dados usados pelo cancelamento contra o fechamento da sessão. }
    FCancelLock: TCriticalSection;
    FCancelReady: Boolean;
    FCancelHandle: Pointer;   // PGcancel, no PostgreSQL
    FBackendId: String;       // CONNECTION_ID(), no MySQL e no MariaDB
    procedure ConnectWithReason;
    procedure PrepareCancel;
    procedure CheckEncryption;
    procedure ReleaseCancel;
    function GetConnected: Boolean;
    function GetDBType: TDBType;
  public
    { Guarda uma cópia de aInfo; não conecta. }
    constructor Create(aInfo: TConnectionInfo);
    destructor Destroy; override;
    { Conecta se necessário. }
    procedure Open;
    { Desfaz o que estiver pendente e desconecta. Não propaga erros: a conexão
      pode já ter caído. }
    procedure Close;
    { Pede ao banco que interrompa o comando em andamento. Pode ser chamado de
      outra thread e pode demorar, pois alguns bancos exigem nova conexão. }
    procedure RequestCancel;
    class function SupportsCancel(aType: TDBType): Boolean;
    property Info: TConnectionInfo read FInfo;
    property DBType: TDBType read GetDBType;
    { Como a conexão está cifrada, segundo o servidor; '' se não estiver ou se ele
      não informar. }
    function Encryption: String;
    property Connection: TSQLConnection read FConnection;
    property Transaction: TTabTransaction read FTransaction;
    property Connected: Boolean read GetConnected;
    property AutoCommit: Boolean read FAutoCommit write FAutoCommit;
  end;

  { Chama TDBSession.RequestCancel fora da thread principal. OnTerminate é
    executado na thread principal. }
  TCancelThread = class(TThread)
  private
    FSession: TDBSession;
    FErrorMessage: String;
  protected
    procedure Execute; override;
  public
    constructor Create(aSession: TDBSession; aOnTerminate: TNotifyEvent);
    property ErrorMessage: String read FErrorMessage;
  end;

  { Conecta, identifica o servidor e desconecta. OnTerminate é executado na
    thread principal. }
  TConnectionTestThread = class(TThread)
  private
    FInfo: TConnectionInfo;
    FErrorMessage: String;
    FServerVersion: String;
    FEncryption: String;
  protected
    procedure Execute; override;
  public
    constructor Create(aInfo: TConnectionInfo; aOnTerminate: TNotifyEvent);
    destructor Destroy; override;
    property ErrorMessage: String read FErrorMessage;
    property ServerVersion: String read FServerVersion;
    property Encryption: String read FEncryption;
  end;

implementation

uses
  dynlibs, ctypes, uconnfactory, sqlite3dyn, postgres3dyn, {$IF FPC_FULLVERSION >= 30204}PQConnection,{$ENDIF} ibase60dyn, mysql80dyn;

{ TTabTransaction }

function TTabTransaction.GetHasPendingWork: Boolean;
begin
  Result := Active and FPendingWork;
end;

procedure TTabTransaction.StartTransaction;
begin
  FPendingWork := False;
  inherited StartTransaction;
end;

procedure TTabTransaction.Commit;
begin
  inherited Commit;
  FPendingWork := False;
end;

procedure TTabTransaction.Rollback;
begin
  inherited Rollback;
  FPendingWork := False;
end;

procedure TTabTransaction.BeginWork(aMayWrite: Boolean);
begin
  if not HasPendingWork then
  begin
    if Active then Rollback;
    StartTransaction;
  end;
  if aMayWrite then
    FPendingWork := True;
end;

{ TDBSession }

constructor TDBSession.Create(aInfo: TConnectionInfo);
begin
  inherited Create;
  FCancelLock := TCriticalSection.Create;
  FInfo := aInfo.Clone;
  FTransaction := TTabTransaction.Create(nil);
end;

destructor TDBSession.Destroy;
begin
  if Assigned(FTransaction) then Close;
  FTransaction.Free;
  FInfo.Free;
  FCancelLock.Free;
  inherited Destroy;
end;

function TDBSession.GetConnected: Boolean;
begin
  Result := Assigned(FConnection) and FConnection.Connected;
end;

function TDBSession.GetDBType: TDBType;
begin
  Result := FInfo.DBType;
end;

{ No MySQL, a SQLDB informa apenas que não conectou; a causa fica na biblioteca. }
procedure TDBSession.ConnectWithReason;
var
  Reason: String;
begin
  try
    FConnection.Open;
  except
    on E: ESQLDatabaseError do
    begin
      if (DBType in [dbMySQL, dbMariaDB]) and Assigned(FConnection.Handle) and Assigned(mysql_error) then
      begin
        Reason := Trim(StrPas(mysql_error(FConnection.Handle)));
        if (Reason <> '') and (Pos(Reason, E.Message) = 0) then
          E.Message := E.Message + LineEnding + Reason;
      end;
      raise;
    end;
  end;
end;

procedure TDBSession.Open;
begin
  if Connected then Exit;
  Close;
  FConnection := CreateDBConnection(FInfo);
  try
    FTransaction.DataBase := FConnection;
    FConnection.Transaction := FTransaction;
    ConnectWithReason;
    HoldClientLibrary(DBType);
    if DBType = dbSQLite3 then
      { Aguarda bloqueios curtos de outras abas em vez de falhar na hora. }
      FConnection.ExecuteDirect('PRAGMA busy_timeout = 5000');
    if DBType = dbMSSQL then
      { A dblib deixa desligadas opções que os demais clientes ligam. Sem elas, o
        SQL Server recusa XML, índices filtrados e colunas calculadas. }
      FConnection.ExecuteDirect('SET ANSI_NULLS, ANSI_PADDING, ANSI_WARNINGS, ARITHABORT, CONCAT_NULL_YIELDS_NULL, ' +
        'ANSI_NULL_DFLT_ON ON');
    CheckEncryption;
    PrepareCancel;
    if FTransaction.Active then FTransaction.Rollback;
  except
    Close;
    raise;
  end;
end;

function TDBSession.Encryption: String;
var
  Query: TSQLQuery;
begin
  Result := '';
  Query := TSQLQuery.Create(nil);
  try
    Query.DataBase := FConnection;
    Query.Transaction := FTransaction;
    case DBType of
      dbPostgres: Query.SQL.Text := 'SELECT version FROM pg_stat_ssl WHERE pid = pg_backend_pid() AND ssl';
      dbMySQL, dbMariaDB: Query.SQL.Text := 'SHOW SESSION STATUS LIKE ''Ssl_version''';
      dbFirebird: Query.SQL.Text := 'SELECT RDB$GET_CONTEXT(''SYSTEM'', ''WIRE_CRYPT_PLUGIN'') FROM RDB$DATABASE';
      else Exit;
    end;
    try
      Query.Open;
      if not Query.EOF then
        Result := Trim(Query.Fields[Query.FieldCount - 1].AsString);
      Query.Close;
    except
      { Versão antiga do servidor, sem essa informação. }
      if FTransaction.Active then FTransaction.Rollback;
    end;
  finally
    Query.Free;
  end;
end;

{ Uma biblioteca antiga pode ignorar a opção em vez de recusá-la. No PostgreSQL
  ela não conecta sem criptografia. }
procedure TDBSession.CheckEncryption;
begin
  if (FInfo.aTLS in [tlsRequire, tlsVerify]) and (DBType <> dbPostgres) and (Encryption = '') then
    raise Exception.Create('Não foi possível confirmar que a conexão está cifrada, como esta conexão exige. ' +
      'Verifique a versão da biblioteca cliente e do servidor.');
end;

procedure TDBSession.Close;
begin
  ReleaseCancel;
  if not Assigned(FConnection) then Exit;
  try
    if FTransaction.Active then FTransaction.Rollback;
  except
    { Conexão perdida: o servidor desfaz a transação por conta própria. }
  end;
  try
    FConnection.Close(True);
  except
  end;
  try
    FConnection.Transaction := nil;
    FTransaction.DataBase := nil;
  except
    { Transação presa a uma conexão perdida: descarta as duas. }
    FreeAndNil(FTransaction);
    FTransaction := TTabTransaction.Create(nil);
  end;
  FreeAndNil(FConnection);
end;

type
  TPQGetCancel = function(aConn: Pointer): Pointer; cdecl;
  TPQFreeCancel = procedure(aCancel: Pointer); cdecl;
  TPQCancel = function(aCancel: Pointer; aBuffer: PAnsiChar; aSize: cint): cint; cdecl;
  TFBCancel = function(aStatus: Pointer; aHandle: Pointer; aOption: Word): PtrInt;
    {$IFDEF WINDOWS}stdcall{$ELSE}cdecl{$ENDIF};

procedure TDBSession.PrepareCancel;
var
  GetCancel: TPQGetCancel;
  Query: TSQLQuery;
begin
  FCancelLock.Enter;
  try
    case DBType of
      dbPostgres:
        begin
          GetCancel := TPQGetCancel(GetProcedureAddress(Postgres3LibraryHandle, 'PQgetCancel'));
          if Assigned(GetCancel) then
            { Desde o Free Pascal 3.2.4, Handle é um objeto do driver. }
            {$IF FPC_FULLVERSION >= 30204}
            FCancelHandle := GetCancel(TPGHandle(FConnection.Handle).NativeConn);
            {$ELSE}
            FCancelHandle := GetCancel(FConnection.Handle);
            {$ENDIF}
        end;
      dbMySQL, dbMariaDB:
        begin
          Query := TSQLQuery.Create(nil);
          try
            Query.DataBase := FConnection;
            Query.Transaction := FTransaction;
            Query.SQL.Text := 'SELECT CONNECTION_ID()';
            Query.Open;
            FBackendId := Query.Fields[0].AsString;
          finally
            Query.Free;
          end;
        end;
    end;
    FCancelReady := True;
  finally
    FCancelLock.Leave;
  end;
end;

procedure TDBSession.ReleaseCancel;
var
  FreeCancel: TPQFreeCancel;
begin
  FCancelLock.Enter;
  try
    FCancelReady := False;
    if Assigned(FCancelHandle) then
    begin
      FreeCancel := TPQFreeCancel(GetProcedureAddress(Postgres3LibraryHandle, 'PQfreeCancel'));
      if Assigned(FreeCancel) then FreeCancel(FCancelHandle);
      FCancelHandle := nil;
    end;
    FBackendId := '';
  finally
    FCancelLock.Leave;
  end;
end;

class function TDBSession.SupportsCancel(aType: TDBType): Boolean;
begin
  Result := aType in [dbPostgres, dbMySQL, dbMariaDB, dbFirebird, dbSQLite3];
end;

procedure TDBSession.RequestCancel;
const
  FB_CANCEL_RAISE = 3;
var
  Cancel: TPQCancel;
  FBCancel: TFBCancel;
  Buffer: array[0..255] of AnsiChar;
  Status: array[0..19] of PtrInt;
  Handle: Pointer;
  Killer: TSQLConnection;
  KillerTrans: TSQLTransaction;
begin
  FCancelLock.Enter;
  try
    if not FCancelReady then Exit;
    case DBType of
      dbSQLite3:
        sqlite3_interrupt(FConnection.Handle);
      dbPostgres:
        begin
          Cancel := TPQCancel(GetProcedureAddress(Postgres3LibraryHandle, 'PQcancel'));
          if not Assigned(FCancelHandle) or not Assigned(Cancel) then
            raise Exception.Create('A biblioteca cliente não oferece cancelamento.');
          FillChar(Buffer, SizeOf(Buffer), 0);
          if Cancel(FCancelHandle, @Buffer[0], SizeOf(Buffer) - 1) = 0 then
            raise Exception.Create(Trim(StrPas(@Buffer[0])));
        end;
      dbFirebird:
        begin
          FBCancel := TFBCancel(GetProcedureAddress(IBaseLibraryHandle, 'fb_cancel_operation'));
          if not Assigned(FBCancel) then
            raise Exception.Create('A biblioteca cliente não oferece cancelamento.');
          Handle := FConnection.Handle;
          FillChar(Status, SizeOf(Status), 0);
          { Um erro aqui indica que o comando já havia terminado. }
          FBCancel(@Status[0], @Handle, FB_CANCEL_RAISE);
        end;
      dbMySQL, dbMariaDB:
        begin
          Killer := CreateDBConnection(FInfo);
          KillerTrans := TSQLTransaction.Create(nil);
          try
            KillerTrans.DataBase := Killer;
            Killer.Transaction := KillerTrans;
            Killer.Open;
            Killer.ExecuteDirect('KILL QUERY ' + FBackendId);
          finally
            KillerTrans.Free;
            Killer.Free;
          end;
        end;
      else
        raise Exception.Create('O driver deste banco não oferece cancelamento.');
    end;
  finally
    FCancelLock.Leave;
  end;
end;

{ TCancelThread }

constructor TCancelThread.Create(aSession: TDBSession; aOnTerminate: TNotifyEvent);
begin
  inherited Create(True);
  FreeOnTerminate := True;
  FSession := aSession;
  OnTerminate := aOnTerminate;
end;

procedure TCancelThread.Execute;
begin
  try
    FSession.RequestCancel;
  except
    on E: Exception do FErrorMessage := E.Message;
  end;
end;

{ TConnectionTestThread }

constructor TConnectionTestThread.Create(aInfo: TConnectionInfo; aOnTerminate: TNotifyEvent);
begin
  inherited Create(True);
  FreeOnTerminate := True;
  FInfo := aInfo.Clone;
  OnTerminate := aOnTerminate;
end;

destructor TConnectionTestThread.Destroy;
begin
  FInfo.Free;
  inherited Destroy;
end;

procedure TConnectionTestThread.Execute;
var
  Session: TDBSession;
begin
  try
    Session := TDBSession.Create(FInfo);
    try
      Session.Open;
      try
        FServerVersion := Trim(Session.Connection.GetConnectionInfo(citServerVersionString));
      except
        { Nem todo driver informa a versão; a conexão já foi comprovada. }
      end;
      FEncryption := Session.Encryption;
    finally
      Session.Free;
    end;
  except
    on E: Exception do FErrorMessage := E.Message;
  end;
end;

end.
