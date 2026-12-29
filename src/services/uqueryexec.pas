unit uqueryexec;

{$mode ObjFPC}{$H+}

{ Execução de consultas e scripts, sem dependência de formulários. }

interface

uses
  Classes, SysUtils, SQLDB;

type
  { Transação de uma aba. Distingue transação apenas aberta por leitura, que
    pode ser reiniciada sem perda, de trabalho a confirmar ou desfazer. }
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

{ Se o comando falhar sem haver trabalho anterior, a transação é encerrada. }
function RunStatement(aQuery: TSQLQuery; aTrans: TTabTransaction; const aSQL: String): Integer;
{ Se o script falhar, os comandos já executados continuam pendentes. O último
  SELECT do script fica aberto em aQuery. }
procedure RunScript(aQuery: TSQLQuery; aScript: TSQLScript; aTrans: TTabTransaction; const aText: String);
function MonotonicNs: Int64;

type
  { TSQLExecThread }

  { Só toca em objetos de banco de dados; aOnDone é chamado por Synchronize, na
    thread principal, pois a LCL não é thread-safe. }
  TSQLExecThread = class(TThread)
  private
    FQuery: TSQLQuery;
    FScript: TSQLScript;
    FTrans: TTabTransaction;
    FIsScript: Boolean;
    FSQL: String;
    FOnDone: TThreadMethod;
    FErrorMessage: String;
    FRowsAffected: Integer;
    FHasError: Boolean;
    FElapsedNs: Int64;
  protected
    procedure Execute; override;
  public
    constructor Create(aQuery: TSQLQuery; aScript: TSQLScript; aTrans: TTabTransaction;
      aIsScript: Boolean; const aSQL: String; aOnDone: TThreadMethod);
    property SQL: String read FSQL;
    property ErrorMessage: String read FErrorMessage;
    property RowsAffected: Integer read FRowsAffected;
    property HasError: Boolean read FHasError;
    property ElapsedNs: Int64 read FElapsedNs;
  end;

implementation

uses
  {$IFDEF WINDOWS}Windows,{$ENDIF} usqltext;

function MonotonicNs: Int64;
{$IFDEF WINDOWS}
var
  Counter, Frequency: Int64;
begin
  Counter := 0;
  Frequency := 1;
  QueryPerformanceFrequency(Frequency);
  QueryPerformanceCounter(Counter);
  { Separa os segundos para não estourar Int64 em consultas longas. }
  Result := (Counter div Frequency) * 1000000000 + ((Counter mod Frequency) * 1000000000) div Frequency;
end;
{$ELSE}
begin
  Result := Int64(GetTickCount64) * 1000000;
end;
{$ENDIF}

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

type
  { Trata ROLLBACK dentro de scripts: enviado direto ao servidor, ele encerraria
    a transação sem a SQLDB saber. COMMIT já é tratado por TSQLScript. }
  TScriptRollback = class
    Query: TSQLQuery;
    Trans: TTabTransaction;
    procedure Directive(Sender: TObject; aDirective, aArgument: AnsiString; var aStop: Boolean);
  end;

procedure TScriptRollback.Directive(Sender: TObject; aDirective, aArgument: AnsiString; var aStop: Boolean);
begin
  if IsRollbackCommand(aDirective + ' ' + aArgument) then
    Trans.RollbackRetaining
  else
  begin
    { ROLLBACK TO SAVEPOINT não encerra a transação. }
    Query.SQL.Text := aDirective + ' ' + aArgument;
    Query.ExecSQL;
  end;
end;

function RunStatement(aQuery: TSQLQuery; aTrans: TTabTransaction; const aSQL: String): Integer;
var
  HadPendingWork: Boolean;
begin
  Result := -1;
  aQuery.Close;

  if IsCommitCommand(aSQL) then
  begin
    if aTrans.Active then aTrans.Commit;
    Exit;
  end;
  if IsRollbackCommand(aSQL) then
  begin
    if aTrans.Active then aTrans.Rollback;
    Exit;
  end;

  HadPendingWork := aTrans.HasPendingWork;
  aTrans.BeginWork(not IsPlainRead(aSQL));
  try
    aQuery.SQL.Text := aSQL;
    case aQuery.SQLConnection.GetStatementInfo(aSQL).StatementType of
      stSelect, stSelectForUpd: aQuery.Open;
      else aQuery.ExecSQL;
    end;
    Result := aQuery.RowsAffected;
  except
    if not HadPendingWork then
      try
        if aTrans.Active then aTrans.Rollback;
      except
        { A conexão pode ter caído; o erro original é o que interessa. }
      end;
    raise;
  end;
end;

procedure RunScript(aQuery: TSQLQuery; aScript: TSQLScript; aTrans: TTabTransaction; const aText: String);
var
  Handler: TScriptRollback;
  LastStatement: String;
begin
  aQuery.Close;
  aTrans.BeginWork(True);

  Handler := TScriptRollback.Create;
  try
    Handler.Query := aQuery;
    Handler.Trans := aTrans;
    if aScript.Directives.IndexOf('ROLLBACK') < 0 then
      aScript.Directives.Add('ROLLBACK');
    aScript.OnDirective := @Handler.Directive;
    aScript.Script.Text := aText;
    aScript.ExecuteScript;
  finally
    { COMMIT no meio do script inicia outra transação e zera a marcação; o que
      veio depois dele continua a confirmar. }
    aTrans.FPendingWork := True;
    aScript.OnDirective := nil;
    Handler.Free;
  end;

  LastStatement := GetLastStatement(aText);
  if IsSelectSQL(LastStatement) then
  begin
    aQuery.SQL.Text := LastStatement;
    aQuery.Open;
  end;
end;

{ TSQLExecThread }

constructor TSQLExecThread.Create(aQuery: TSQLQuery; aScript: TSQLScript; aTrans: TTabTransaction;
  aIsScript: Boolean; const aSQL: String; aOnDone: TThreadMethod);
begin
  inherited Create(True);
  FreeOnTerminate := True;
  FQuery := aQuery;
  FScript := aScript;
  FTrans := aTrans;
  FIsScript := aIsScript;
  FSQL := aSQL;
  FOnDone := aOnDone;
  FRowsAffected := -1;
end;

procedure TSQLExecThread.Execute;
var
  StartNs: Int64;
begin
  StartNs := MonotonicNs;
  try
    if FIsScript then
      RunScript(FQuery, FScript, FTrans, FSQL)
    else
      FRowsAffected := RunStatement(FQuery, FTrans, FSQL);
  except
    on E: Exception do
    begin
      FHasError := True;
      FErrorMessage := E.Message;
    end;
  end;
  FElapsedNs := MonotonicNs - StartNs;
  Synchronize(FOnDone);
end;

end.
