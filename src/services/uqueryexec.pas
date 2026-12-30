unit uqueryexec;

{$mode ObjFPC}{$H+}

{ Execução de instruções e scripts, sem dependência de formulários. As linhas são
  copiadas para a memória: o resultado não depende mais da conexão, continua
  disponível após COMMIT e pode haver vários por execução. }

interface

uses
  Classes, SysUtils, Contnrs, DB, BufDataset, udbtypes, udbsession, usqltext;

var
  { Memória reservada às linhas de um resultado. O processo de 32 bits só endereça
    2 GB, divididos entre todas as abas. }
  {$IFDEF CPU64}
  MaxResultBytes: Int64 = Int64(2) * 1024 * 1024 * 1024;
  {$ELSE}
  MaxResultBytes: Int64 = Int64(512) * 1024 * 1024;
  {$ENDIF}

type
  EExecutionCanceled = class(Exception);

  TExecResult = class
  public
    SQL: String;
    Line: Integer;              // linha da instrução no texto executado
    Data: TBufDataset;          // nil quando a instrução não devolve linhas
    Truncated: Boolean;         // há mais linhas do que o limite
    MemoryLimited: Boolean;     // Truncated por MaxResultBytes, e não por aMaxRows
    RowsAffected: Int64;        // -1 quando o driver não informa
    ElapsedNs: Int64;
    ErrorMessage: String;
    Note: String;               // aviso sobre a transação
    destructor Destroy; override;
    { Entrega Data ao chamador, que passa a ser o dono. }
    function ExtractData: TBufDataset;
  end;

  TCancelCheck = function: Boolean of object;

  TResultColumn = record
    Name: String;               // nunca vazio nem repetido
    Kind: TFieldType;
  end;
  TResultColumns = array of TResultColumn;

  { Recebe as linhas uma a uma, em vez de guardá-las na memória. }
  TRowSink = class
  public
    procedure BeginRows(const aColumns: TResultColumns); virtual; abstract;
    procedure WriteRow(aFields: TFields); virtual; abstract;
    procedure EndRows; virtual; abstract;
  end;

{ aMaxRows = 0 carrega todas as linhas. Se a instrução falhar sem haver trabalho
  anterior, a transação é encerrada. O chamador é dono do resultado. Com aSink, as
  linhas vão para ele e Data fica nil. }
function RunStatement(aSession: TDBSession; const aSQL: String; aMaxRows: Integer = 0;
  aCanceled: TCancelCheck = nil; aSink: TRowSink = nil): TExecResult;
{ Executa em ordem e para no primeiro erro, registrado no último resultado. Os
  comandos já executados continuam pendentes. }
procedure RunStatements(aSession: TDBSession; const aStatements: TSQLStatements; aMaxRows: Integer;
  aCanceled: TCancelCheck; aResults: TObjectList; aSink: TRowSink = nil);
{ Envia as linhas a partir do início e devolve quantas foram. }
function SendRows(aData: TDataSet; const aColumns: TResultColumns; aSink: TRowSink; aCanceled: TCancelCheck): Int64;
{ Colunas de um resultado já carregado. }
function DataColumns(aData: TDataSet): TResultColumns;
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
    FSink: TRowSink;
    function IsCanceled: Boolean;
    procedure Finish;
  protected
    procedure Execute; override;
  public
    constructor Create(aSession: TDBSession; const aStatements: TSQLStatements; aMaxRows: Integer;
      aOnDone: TNotifyEvent; aSink: TRowSink = nil);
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
    { A thread é dona. }
    property Sink: TRowSink read FSink;
  end;

implementation

uses
  {$IFDEF WINDOWS}Windows,{$ENDIF} Math, StrUtils, RegExpr, DBConst, SQLDB;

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
  private
    FCursorOpen: Boolean;
    FBlockRows: Integer;
    procedure OpenBlock;
  public
    { Devolve True se há linhas a ler. }
    function Run(aType: TDBType): Boolean;
    { Chamar antes de encerrar a transação: no Oracle, o comando deixa de ser
      válido com ela e não pode mais ser liberado. }
    procedure Release;
    { Lê por um cursor no servidor, em blocos. A biblioteca do PostgreSQL carrega
      na memória tudo o que a consulta devolver, mesmo o que não será lido. }
    procedure RunCursor(aAllRows: Boolean);
    procedure NextRow;
  end;

const
  CURSOR_NAME = 'exsql_linhas';
  CURSOR_PREFIX = 'DECLARE ' + CURSOR_NAME + ' BINARY NO SCROLL CURSOR FOR'#10;
  BLOCK_ROWS = 2000;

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

procedure TExecQuery.Release;
begin
  Close;
  UnPrepare;
  if FCursorOpen then
  begin
    FCursorOpen := False;
    SQLConnection.ExecuteDirect('CLOSE ' + CURSOR_NAME);
  end;
end;

{ Desconta da mensagem do PostgreSQL a linha acrescentada antes da consulta. }
function WithoutCursor(const aMessage: String): String;
var
  Reg: TRegExpr;

  procedure Discount(const aExpression: String; aAmount: Integer);
  var
    Value: String;
  begin
    Reg.Expression := aExpression;
    if not Reg.Exec(Result) then Exit;
    Value := IntToStr(Max(StrToIntDef(Reg.Match[2], 0) - aAmount, 1));
    { Mantém a largura: a linha seguinte aponta a coluna do erro. }
    if aAmount = 1 then Value := AddChar('0', Value, Reg.MatchLen[2]);
    Result := Copy(Result, 1, Reg.MatchPos[2] - 1) + Value + Copy(Result, Reg.MatchPos[2] + Reg.MatchLen[2], MaxInt);
  end;

begin
  Result := aMessage;
  Reg := TRegExpr.Create;
  try
    Reg.ModifierM := True;
    Discount('^(LINE |LINHA )(\d+):', 1);
    Discount('^(Character: )(\d+)', Length(CURSOR_PREFIX));
  finally
    Reg.Free;
  end;
end;

procedure TExecQuery.RunCursor(aAllRows: Boolean);
begin
  if aAllRows then
    { O padrão favorece planos que entregam logo as primeiras linhas. }
    SQLConnection.ExecuteDirect('SET LOCAL cursor_tuple_fraction = 1');
  try
    SQLConnection.ExecuteDirect(CURSOR_PREFIX + SQL.Text);
  except
    on E: EDatabaseError do
    begin
      E.Message := WithoutCursor(E.Message);
      raise;
    end;
  end;
  FCursorOpen := True;
  SQL.Text := Format('FETCH FORWARD %d FROM %s', [BLOCK_ROWS, CURSOR_NAME]);
  OpenBlock;
end;

procedure TExecQuery.OpenBlock;
begin
  Close;
  Open;
  FBlockRows := 0;
end;

procedure TExecQuery.NextRow;
begin
  Next;
  Inc(FBlockRows);
  if EOF and FCursorOpen and (FBlockRows = BLOCK_ROWS) then OpenBlock;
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

{ O TBufDataset transforma em NULL um texto ou binário vazio. Aqui a diferença é
  mantida: grava um byte e depois zera o tamanho. }
procedure SetEmptyBlob(aField: TField);
var
  Content: TBufBlobField;
begin
  aField.AsString := ' ';
  if not aField.DataSet.GetFieldData(aField, @Content) then Exit;
  ReAllocMem(Content.BlobBuffer^.Buffer, 0);
  Content.BlobBuffer^.Size := 0;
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
  if aTarget.IsNull and aTarget.IsBlob then SetEmptyBlob(aTarget);
end;

function ReadColumns(aQuery: TSQLQuery; aType: TDBType): TResultColumns;
var
  i, j: Integer;
begin
  Result := nil;
  SetLength(Result, aQuery.FieldCount);
  for i := 0 to High(Result) do
  begin
    Result[i].Kind := MemoryFieldType(aQuery.Fields[i].DataType);
    { DATE no Oracle também guarda a hora. }
    if (aType = dbOracle) and (Result[i].Kind = ftDate) then Result[i].Kind := ftDateTime;
    Result[i].Name := aQuery.Fields[i].FieldName;
    j := 0;
    while (j < i) and not SameText(Result[j].Name, Result[i].Name) do Inc(j);
    if (Result[i].Name = '') or (j < i) then
      Result[i].Name := Trim(Result[i].Name + ' ' + IntToStr(i + 1));
  end;
end;

function DataColumns(aData: TDataSet): TResultColumns;
var
  i: Integer;
begin
  Result := nil;
  SetLength(Result, aData.FieldCount);
  for i := 0 to High(Result) do
  begin
    Result[i].Name := aData.Fields[i].FieldName;
    Result[i].Kind := aData.Fields[i].DataType;
  end;
end;

procedure CheckCanceled(aCanceled: TCancelCheck);
begin
  if Assigned(aCanceled) and aCanceled() then
    raise EExecutionCanceled.Create('Execução cancelada pelo usuário.');
end;

function SendRows(aData: TDataSet; const aColumns: TResultColumns; aSink: TRowSink; aCanceled: TCancelCheck): Int64;
begin
  Result := 0;
  aSink.BeginRows(aColumns);
  while not aData.EOF do
  begin
    CheckCanceled(aCanceled);
    aSink.WriteRow(aData.Fields);
    Inc(Result);
    if aData is TExecQuery then
      TExecQuery(aData).NextRow
    else
      aData.Next;
  end;
  CheckCanceled(aCanceled);
  aSink.EndRows;
end;

function LoadRows(aQuery: TExecQuery; aType: TDBType; aMaxRows: Integer; aCanceled: TCancelCheck;
  out aTruncated, aMemoryLimited: Boolean): TBufDataset;
const
  MERGE_ROWS = 500;
var
  Used: Int64;
  i, Count: Integer;
  Source: TField;
  Def: TFieldDef;
  Columns: TResultColumns;
  Kind: TFieldType;
  Size: Integer;
begin
  aTruncated := False;
  aMemoryLimited := False;
  Columns := ReadColumns(aQuery, aType);
  Result := TBufDataset.Create(nil);
  try
    for i := 0 to aQuery.FieldCount - 1 do
    begin
      Source := aQuery.Fields[i];
      Kind := Columns[i].Kind;
      Size := Source.Size;
      { O driver do Oracle mede textos em bytes; em memória cada letra já reserva
        quatro. }
      if (aType = dbOracle) and (Kind = ftString) then Size := (Size + 3) div 4;
      if Kind in [ftString, ftGuid] then
        Def := TFieldDef.Create(Result.FieldDefs, Columns[i].Name, Kind, Size, False, i + 1, CP_UTF8)
      else
        Def := TFieldDef.Create(Result.FieldDefs, Columns[i].Name, Kind, Size, False, i + 1);
      if Source is TFMTBCDField then
        Def.Precision := TFMTBCDField(Source).Precision;
    end;
    Result.CreateDataset;

    Count := 0;
    Used := 0;
    while not aQuery.EOF do
    begin
      CheckCanceled(aCanceled);
      aMemoryLimited := Used > MaxResultBytes;
      if aMemoryLimited or ((aMaxRows > 0) and (Count >= aMaxRows)) then
      begin
        aTruncated := True;
        Break;
      end;
      Result.Append;
      for i := 0 to aQuery.FieldCount - 1 do
      begin
        CopyField(aQuery.Fields[i], Result.Fields[i]);
        if Result.Fields[i].IsBlob then
          Inc(Used, TBlobField(Result.Fields[i]).BlobSize);
      end;
      Result.Post;
      Inc(Used, Result.RecordSize);
      Inc(Count);
      { Não há o que desfazer. O registro de alterações cresce de uma em uma linha,
        e o custo de mantê-lo seria proporcional ao quadrado do total. }
      if Count mod MERGE_ROWS = 0 then Result.MergeChangeLog;
      aQuery.NextRow;
    end;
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

{ Sem limite no servidor, a biblioteca do MySQL carregaria na memória tudo o que a
  consulta devolver. Um LIMIT na própria consulta continua valendo. Devolve o valor
  a restaurar; '' se nada mudou, inclusive quando o servidor não aceita: a consulta
  funciona sem o limite. }
function LimitRows(aSession: TDBSession; aMaxRows: Integer): String;
var
  Query: TSQLQuery;
  Current: QWord;
begin
  Result := '';
  Query := TSQLQuery.Create(nil);
  try
    try
      Query.DataBase := aSession.Connection;
      Query.Transaction := aSession.Transaction;
      Query.SQL.Text := 'SELECT CONCAT(@@sql_select_limit)';
      Query.Open;
      if not TryStrToQWord(Query.Fields[0].AsString, Current) or (Current <= QWord(aMaxRows)) then Exit;
      aSession.Connection.ExecuteDirect('SET sql_select_limit = ' + IntToStr(Int64(aMaxRows) + 1));
      Result := UIntToStr(Current);
    except
      on E: ESQLDatabaseError do ;
    end;
  finally
    Query.Free;
  end;
end;

procedure RestoreLimit(aSession: TDBSession; const aLimit: String);
begin
  aSession.Connection.ExecuteDirect('SET sql_select_limit = ' + aLimit);
end;

function IsLoneEnd(const aSQL: String; aType: TDBType): Boolean;
begin
  Result := (aType in [dbPostgres, dbSQLite3]) and SameText(Trim(aSQL), 'END');
end;

function RunStatement(aSession: TDBSession; const aSQL: String; aMaxRows: Integer;
  aCanceled: TCancelCheck; aSink: TRowSink): TExecResult;
var
  Query: TExecQuery;
  Trans: TTabTransaction;
  HadPendingWork, MayWrite, Implicit, UseCursor: Boolean;
  OldLimit: String;
  StartNs: Int64;
begin
  Trans := aSession.Transaction;
  Result := TExecResult.Create;
  Query := nil;
  OldLimit := '';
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
      { Atribuir a Text trocaria toda quebra de linha pela do sistema, até dentro
        de textos entre aspas. }
      Query.SQL.LineBreak := #10;
      Query.SQL.Clear;
      Query.SQL.Add(AdaptSQL(aSQL, aSession.DBType));
      try
        if ForbidsTransaction(aSQL, aSession.DBType) then
        begin
          RunOutsideTransaction(aSession, Query);
          Exit;
        end;

        Trans.BeginWork(MayWrite);
        { Só quando nada é gravado: limitar uma consulta que chama uma função
          desconhecida mudaria quantas vezes a função é executada. }
        UseCursor := not MayWrite and (aSession.DBType = dbPostgres);
        if not MayWrite and (aSession.DBType in [dbMySQL, dbMariaDB]) and (aMaxRows > 0) and not Assigned(aSink) then
          OldLimit := LimitRows(aSession, aMaxRows);
        if UseCursor then
          Query.RunCursor(Assigned(aSink) or (aMaxRows = 0));
        if not UseCursor and not Query.Run(aSession.DBType) then
          Result.RowsAffected := Query.RowsAffected
        else if Assigned(aSink) then
          Result.RowsAffected := SendRows(Query, ReadColumns(Query, aSession.DBType), aSink, aCanceled)
        else
        begin
          Result.Data := LoadRows(Query, aSession.DBType, aMaxRows, aCanceled, Result.Truncated, Result.MemoryLimited);
          Result.RowsAffected := Result.Data.RecordCount;
        end;
        Query.Release;
        if OldLimit <> '' then RestoreLimit(aSession, OldLimit);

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
          Query.Release;
        except
          { Em uma transação com erro, o cursor já não existe. }
        end;
        try
          if OldLimit <> '' then RestoreLimit(aSession, OldLimit);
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
  aCanceled: TCancelCheck; aResults: TObjectList; aSink: TRowSink);
var
  i: Integer;
  Item: TExecResult;
  StartNs: Int64;
begin
  for i := 0 to High(aStatements) do
  begin
    StartNs := MonotonicNs;
    try
      CheckCanceled(aCanceled);
      Item := RunStatement(aSession, aStatements[i].Text, aMaxRows, aCanceled, aSink);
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
  aOnDone: TNotifyEvent; aSink: TRowSink);
begin
  inherited Create(True);
  FreeOnTerminate := True;
  FSession := aSession;
  FStatements := aStatements;
  FMaxRows := aMaxRows;
  FOnDone := aOnDone;
  FSink := aSink;
  FResults := TObjectList.Create(True);
end;

destructor TSQLExecThread.Destroy;
begin
  FResults.Free;
  FSink.Free;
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
    RunStatements(FSession, FStatements, FMaxRows, @IsCanceled, FResults, FSink);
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
