unit uqueryexec;

{$mode ObjFPC}{$H+}

{ Execução de instruções e scripts, sem dependência de formulários. As linhas são
  copiadas para a memória: o resultado não depende mais da conexão, continua
  disponível após COMMIT e pode haver vários por execução. }

interface

uses
  Classes, SysUtils, Contnrs, DB, BufDataset, udbtypes, udbsession, usqltext;

type
  EExecutionCanceled = class(Exception);

  TExecResult = class
  public
    SQL: String;
    Line: Integer;              // linha da instrução no texto executado
    Data: TBufDataset;          // nil quando a instrução não devolve linhas
    Truncated: Boolean;         // há mais linhas do que o limite
    RowsAffected: Int64;        // -1 quando o driver não informa
    ElapsedNs: Int64;
    ErrorMessage: String;
    Note: String;               // aviso sobre a transação
    destructor Destroy; override;
    { Entrega Data ao chamador, que passa a ser o dono. }
    function ExtractData: TBufDataset;
  end;

  TCancelCheck = function: Boolean of object;

{ aMaxRows = 0 carrega todas as linhas. Se a instrução falhar sem haver trabalho
  anterior, a transação é encerrada. O chamador é dono do resultado. }
function RunStatement(aSession: TDBSession; const aSQL: String; aMaxRows: Integer = 0;
  aCanceled: TCancelCheck = nil): TExecResult;
{ Executa em ordem e para no primeiro erro, registrado no último resultado. Os
  comandos já executados continuam pendentes. }
procedure RunStatements(aSession: TDBSession; const aStatements: TSQLStatements; aMaxRows: Integer;
  aCanceled: TCancelCheck; aResults: TObjectList);
function MonotonicNs: Int64;

type
  { Só toca em objetos de banco de dados; aOnDone é chamado na thread principal,
    pois a LCL não é thread-safe. Conecta a sessão se necessário. }
  TSQLExecThread = class(TThread)
  private
    FSession: TDBSession;
    FStatements: TSQLStatements;
    FMaxRows: Integer;
    FOnDone: TNotifyEvent;
    FResults: TObjectList;
    FErrorMessage: String;
    FElapsedNs: Int64;
    FCanceled: Boolean;
    FAbandoned: Boolean;
    function IsCanceled: Boolean;
    procedure Finish;
  protected
    procedure Execute; override;
  public
    constructor Create(aSession: TDBSession; const aStatements: TSQLStatements; aMaxRows: Integer;
      aOnDone: TNotifyEvent);
    destructor Destroy; override;
    { Impede novas instruções; interromper a atual cabe a TDBSession.RequestCancel. }
    procedure Cancel;
    { Para drivers sem cancelamento: aOnDone não será chamado, e a thread passa a
      ser dona da sessão, que desfaz e fecha quando o banco responder. }
    procedure Abandon;
    property Results: TObjectList read FResults;
    { Falha ao conectar; erros de instruções ficam em Results. }
    property ErrorMessage: String read FErrorMessage;
    property ElapsedNs: Int64 read FElapsedNs;
    property Canceled: Boolean read FCanceled;
  end;

implementation

uses
  {$IFDEF WINDOWS}Windows,{$ENDIF} DBConst, SQLDB;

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

{ TExecResult }

destructor TExecResult.Destroy;
begin
  Data.Free;
  inherited Destroy;
end;

function TExecResult.ExtractData: TBufDataset;
begin
  Result := Data;
  Data := nil;
end;

type
  { A SQLDB só sabe se um comando devolve linhas ao prepará-lo ou executá-lo. }
  TExecQuery = class(TSQLQuery)
  public
    { Devolve True se há linhas a ler. }
    function Run(aType: TDBType): Boolean;
  end;

function TExecQuery.Run(aType: TDBType): Boolean;
var
  Kind: TStatementType;
begin
  Kind := SQLConnection.GetStatementInfo(SQL.Text).StatementType;
  if (Kind in [stInsert, stUpdate, stDelete, stDDL, stStartTrans, stCommit, stRollback]) and
     not ReturnsRows(SQL.Text, aType) then
  begin
    ExecSQL;
    Exit(False);
  end;

  Prepare;
  if not Cursor.FSelectable then
  begin
    ExecSQL;
    Exit(False);
  end;
  try
    Open;
    Result := True;
  except
    on E: EDatabaseError do
    begin
      { Já executou e o banco respondeu sem linhas. }
      if Pos(SErrNoSelectStatement, E.Message) = 0 then raise;
      Result := False;
    end;
  end;
end;

function MemoryFieldType(aType: TFieldType): TFieldType;
begin
  case aType of
    ftAutoInc: Result := ftInteger;
    ftTimeStamp: Result := ftDateTime;
    ftFixedChar: Result := ftString;
    ftFixedWideChar: Result := ftWideString;
    ftOraClob, ftFmtMemo: Result := ftMemo;
    ftOraBlob, ftGraphic, ftParadoxOle, ftDBaseOle, ftTypedBinary: Result := ftBlob;
    else Result := aType;
  end;
end;

procedure CopyField(aSource, aTarget: TField);
begin
  if aSource.IsNull then Exit;
  case aTarget.DataType of
    ftSmallint, ftInteger, ftWord: aTarget.AsInteger := aSource.AsInteger;
    ftLargeint: aTarget.AsLargeInt := aSource.AsLargeInt;
    ftBoolean: aTarget.AsBoolean := aSource.AsBoolean;
    ftFloat: aTarget.AsFloat := aSource.AsFloat;
    ftCurrency: aTarget.AsCurrency := aSource.AsCurrency;
    ftBCD, ftFMTBcd: aTarget.AsBCD := aSource.AsBCD;
    ftDate, ftTime, ftDateTime: aTarget.AsDateTime := aSource.AsDateTime;
    ftWideString, ftWideMemo: aTarget.AsUnicodeString := aSource.AsUnicodeString;
    ftBlob, ftBytes, ftVarBytes: aTarget.AsBytes := aSource.AsBytes;
    else aTarget.AsString := aSource.AsString;
  end;
end;

function LoadRows(aQuery: TSQLQuery; aMaxRows: Integer; aCanceled: TCancelCheck; out aTruncated: Boolean): TBufDataset;
var
  i, Count: Integer;
  Source: TField;
  Def: TFieldDef;
  Kind: TFieldType;
  FieldName: String;
begin
  aTruncated := False;
  Result := TBufDataset.Create(nil);
  try
    for i := 0 to aQuery.FieldCount - 1 do
    begin
      Source := aQuery.Fields[i];
      Kind := MemoryFieldType(Source.DataType);
      FieldName := Source.FieldName;
      if (FieldName = '') or (Result.FieldDefs.IndexOf(FieldName) >= 0) then
        FieldName := Trim(FieldName + ' ' + IntToStr(i + 1));
      if Kind in [ftString, ftGuid] then
        Def := TFieldDef.Create(Result.FieldDefs, FieldName, Kind, Source.Size, False, i + 1, CP_UTF8)
      else
        Def := TFieldDef.Create(Result.FieldDefs, FieldName, Kind, Source.Size, False, i + 1);
      if Source is TFMTBCDField then
        Def.Precision := TFMTBCDField(Source).Precision;
    end;
    Result.CreateDataset;

    Count := 0;
    while not aQuery.EOF do
    begin
      if Assigned(aCanceled) and aCanceled() then
        raise EExecutionCanceled.Create('Execução cancelada pelo usuário.');
      if (aMaxRows > 0) and (Count >= aMaxRows) then
      begin
        aTruncated := True;
        Break;
      end;
      Result.Append;
      for i := 0 to aQuery.FieldCount - 1 do
        CopyField(aQuery.Fields[i], Result.Fields[i]);
      Result.Post;
      Inc(Count);
      aQuery.Next;
    end;
    { Não há o que desfazer: libera o registro de alterações. }
    Result.MergeChangeLog;
    Result.First;
  except
    Result.Free;
    raise;
  end;
end;

{ O driver do PostgreSQL só interpreta corretamente números e datas de comandos
  que começam com SELECT. }
function AdaptSQL(const aSQL: String; aType: TDBType): String;
var
  Tokens: TSQLTokens;
begin
  Result := aSQL;
  if aType <> dbPostgres then Exit;
  Tokens := TokenizeSQL(aSQL, aType);
  if (Length(Tokens) > 0) and (Tokens[0].Kind = tkWord) and
     ((Tokens[0].Text = 'VALUES') or (Tokens[0].Text = 'TABLE')) then
    Result := 'SELECT * FROM (' + aSQL + LineEnding + ') AS resultado';
end;

procedure RunOutsideTransaction(aSession: TDBSession; aQuery: TSQLQuery);
begin
  if aSession.Transaction.HasPendingWork then
    raise Exception.Create('Este comando não pode ser executado com alterações pendentes. Use Commit ou Rollback antes.');
  aSession.Transaction.BeginWork(False);
  { A SQLDB sempre mantém uma transação; ela é suspensa só durante o comando. }
  aSession.Connection.ExecuteDirect('COMMIT');
  try
    aSession.Connection.ExecuteDirect(aQuery.SQL.Text);
  finally
    aSession.Connection.ExecuteDirect('BEGIN');
    aSession.Transaction.Rollback;
  end;
end;

function IsLoneEnd(const aSQL: String; aType: TDBType): Boolean;
begin
  Result := (aType in [dbPostgres, dbSQLite3]) and SameText(Trim(aSQL), 'END');
end;

function RunStatement(aSession: TDBSession; const aSQL: String; aMaxRows: Integer;
  aCanceled: TCancelCheck): TExecResult;
var
  Query: TExecQuery;
  Trans: TTabTransaction;
  HadPendingWork, MayWrite, Implicit: Boolean;
  StartNs: Int64;
begin
  Trans := aSession.Transaction;
  Result := TExecResult.Create;
  Query := nil;
  StartNs := MonotonicNs;
  try
    try
      Result.SQL := aSQL;
      Result.RowsAffected := -1;

      if IsCommitCommand(aSQL) or IsLoneEnd(aSQL, aSession.DBType) then
      begin
        if Trans.Active then Trans.Commit;
        Result.Note := 'Alterações confirmadas.';
        Exit;
      end;
      if IsRollbackCommand(aSQL) then
      begin
        if Trans.Active then Trans.Rollback;
        Result.Note := 'Alterações desfeitas.';
        Exit;
      end;
      if IsBeginCommand(aSQL, aSession.DBType) then
      begin
        Result.Note := 'O ExSQL já inicia a transação da aba; o comando foi ignorado.';
        if aSession.AutoCommit then
          Result.Note := Result.Note + ' Desative o autocommit para controlar a transação.';
        Exit;
      end;

      HadPendingWork := Trans.HasPendingWork;
      MayWrite := not IsPlainRead(aSQL, aSession.DBType);
      Implicit := CommitsImplicitly(aSQL, aSession.DBType);
      Query := TExecQuery.Create(nil);
      Query.DataBase := aSession.Connection;
      Query.Transaction := Trans;
      { O SQL vai ao banco como foi escrito: ":nome" não é parâmetro. }
      Query.ParamCheck := False;
      Query.ParseSQL := False;
      Query.UniDirectional := True;
      Query.SQL.Text := AdaptSQL(aSQL, aSession.DBType);
      try
        if ForbidsTransaction(aSQL, aSession.DBType) then
        begin
          RunOutsideTransaction(aSession, Query);
          Exit;
        end;

        Trans.BeginWork(MayWrite);
        if Query.Run(aSession.DBType) then
        begin
          Result.Data := LoadRows(Query, aMaxRows, aCanceled, Result.Truncated);
          Result.RowsAffected := Result.Data.RecordCount;
        end
        else
          Result.RowsAffected := Query.RowsAffected;
        Query.Close;

        if Implicit then
        begin
          Trans.Commit;
          Result.Note := 'O banco confirma automaticamente este tipo de comando e o que estava pendente.';
        end
        else if aSession.AutoCommit or not Trans.HasPendingWork then
          { Uma leitura não deixa transação aberta no servidor. }
          Trans.Commit;
      except
        try
          Query.Close;
          if Implicit then
            { Mesmo falhando, estes comandos confirmam o que havia antes. }
            Trans.Commit
          else if Trans.Active and (aSession.AutoCommit or not HadPendingWork) then
            Trans.Rollback;
        except
          { A conexão pode ter caído; o erro original é o que interessa. }
        end;
        raise;
      end;
    finally
      Query.Free;
      Result.ElapsedNs := MonotonicNs - StartNs;
    end;
  except
    Result.Free;
    raise;
  end;
end;

procedure RunStatements(aSession: TDBSession; const aStatements: TSQLStatements; aMaxRows: Integer;
  aCanceled: TCancelCheck; aResults: TObjectList);
var
  i: Integer;
  Item: TExecResult;
  StartNs: Int64;
begin
  for i := 0 to High(aStatements) do
  begin
    StartNs := MonotonicNs;
    try
      if Assigned(aCanceled) and aCanceled() then
        raise EExecutionCanceled.Create('Execução cancelada pelo usuário.');
      Item := RunStatement(aSession, aStatements[i].Text, aMaxRows, aCanceled);
      Item.Line := aStatements[i].Line;
      aResults.Add(Item);
    except
      on E: Exception do
      begin
        Item := TExecResult.Create;
        Item.SQL := aStatements[i].Text;
        Item.Line := aStatements[i].Line;
        Item.RowsAffected := -1;
        Item.ElapsedNs := MonotonicNs - StartNs;
        Item.ErrorMessage := E.Message;
        aResults.Add(Item);
        Exit;
      end;
    end;
  end;
end;

{ TSQLExecThread }

constructor TSQLExecThread.Create(aSession: TDBSession; const aStatements: TSQLStatements; aMaxRows: Integer;
  aOnDone: TNotifyEvent);
begin
  inherited Create(True);
  FreeOnTerminate := True;
  FSession := aSession;
  FStatements := aStatements;
  FMaxRows := aMaxRows;
  FOnDone := aOnDone;
  FResults := TObjectList.Create(True);
end;

destructor TSQLExecThread.Destroy;
begin
  FResults.Free;
  inherited Destroy;
end;

function TSQLExecThread.IsCanceled: Boolean;
begin
  Result := FCanceled;
end;

procedure TSQLExecThread.Cancel;
begin
  FCanceled := True;
end;

procedure TSQLExecThread.Abandon;
begin
  FCanceled := True;
  FAbandoned := True;
end;

{ Executado na thread principal, assim como Abandon: não há disputa entre os dois. }
procedure TSQLExecThread.Finish;
begin
  if not FAbandoned then
    FOnDone(Self);
end;

procedure TSQLExecThread.Execute;
var
  StartNs: Int64;
begin
  StartNs := MonotonicNs;
  try
    FSession.Open;
    RunStatements(FSession, FStatements, FMaxRows, @IsCanceled, FResults);
  except
    on E: Exception do
      FErrorMessage := E.Message;
  end;
  FElapsedNs := MonotonicNs - StartNs;
  Synchronize(@Finish);
  if FAbandoned then
    FSession.Free;
end;

end.
