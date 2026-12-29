unit uoracleconn;

{$mode ObjFPC}{$H+}

{ Driver Oracle da SQLDB, com a leitura de textos e de tipos completada. }

interface

uses
  SQLDB, DB, OracleConnection, ocidyn, oratypes;

type
  TOracleTextConnection = class(TOracleConnection)
  private
    { O registro de erros do driver é privado; este tem a mesma função. }
    FEnvironment: POCIEnv;
    FErrors: POCIError;
    procedure Check(aStatus: Integer);
    procedure ReadAsText(aCursor: TOracleCursor; aIndex, aSize: Integer);
    procedure SetPrefetch(aCursor: TOracleCursor; aRows: ub4);
  protected
    procedure DoInternalConnect; override;
    procedure DoInternalDisconnect; override;
    procedure PrepareStatement(aCursor: TSQLCursor; aTransaction: TSQLTransaction; aSQL: String; aParams: TParams); override;
    procedure AddFieldDefs(aCursor: TSQLCursor; aFieldDefs: TFieldDefs); override;
  end;

implementation

const
  UTF8_CHARSET = 873;
  { O Oracle informa o tamanho em bytes do banco. Uma letra que ocupa um byte
    nele ocupa até três em UTF-8. }
  UTF8_FACTOR = 3;

  { Sem isto, cada linha custa uma ida ao servidor. }
  PREFETCH_ROWS = 200;

  TYPE_ROWID = 11;
  TYPE_RAW = 23;
  TYPE_ROWID_DESCRIPTOR = 104;
  TYPE_INTERVAL_YM = 189;
  TYPE_INTERVAL_DS = 190;
  TYPE_UROWID = 208;

type
  { Dá acesso aos campos protegidos do cursor. }
  TCursorAccess = class(TOracleCursor);

procedure TOracleTextConnection.Check(aStatus: Integer);
var
  Code: sb4;
  Buffer: array[0..1023] of Char;
begin
  if aStatus <> OCI_ERROR then Exit;
  Code := 0;
  Buffer[0] := #0;
  OCIErrorGet(FErrors, 1, nil, Code, @Buffer[0], SizeOf(Buffer), OCI_HTYPE_ERROR);
  raise EOraDatabaseError.CreateFmt('%s', [String(PChar(@Buffer[0]))], Self, Code, '');
end;

procedure TOracleTextConnection.DoInternalConnect;
begin
  inherited DoInternalConnect;
  if (OCIEnvNlsCreate(FEnvironment, OCI_DEFAULT, nil, nil, nil, nil, 0, nil, UTF8_CHARSET, UTF8_CHARSET) <> OCI_SUCCESS) or
     (OCIHandleAlloc(FEnvironment, FErrors, OCI_HTYPE_ERROR, 0, nil) <> OCI_SUCCESS) then
    DatabaseError('Não foi possível iniciar o cliente Oracle.', Self);
end;

procedure TOracleTextConnection.DoInternalDisconnect;
begin
  { Liberar o ambiente libera também o registro de erros. }
  if Assigned(FEnvironment) then OCIHandleFree(FEnvironment, OCI_HTYPE_ENV);
  FEnvironment := nil;
  FErrors := nil;
  inherited DoInternalDisconnect;
end;

procedure TOracleTextConnection.SetPrefetch(aCursor: TOracleCursor; aRows: ub4);
begin
  Check(OCIAttrSet(TCursorAccess(aCursor).FOciStmt, OCI_HTYPE_STMT, @aRows, SizeOf(aRows), OCI_ATTR_PREFETCH_ROWS, FErrors));
end;

procedure TOracleTextConnection.PrepareStatement(aCursor: TSQLCursor; aTransaction: TSQLTransaction; aSQL: String;
  aParams: TParams);
begin
  inherited PrepareStatement(aCursor, aTransaction, aSQL, aParams);
  { O driver trata blocos PL/SQL, MERGE e CALL como consultas. }
  aCursor.FSelectable := aCursor.FStatementType = stSelect;
  { Nenhuma linha vem antes de AddFieldDefs conferir os tipos: trazer um objeto
    derruba o cliente Oracle. }
  if aCursor.FSelectable then SetPrefetch(aCursor as TOracleCursor, 0);
end;

{ Redefine a coluna como texto de até aSize bytes. }
procedure TOracleTextConnection.ReadAsText(aCursor: TOracleCursor; aIndex, aSize: Integer);
var
  Define: POCIDefine;
begin
  with TCursorAccess(aCursor) do
  begin
    ReAllocMem(FieldBuffers[aIndex].Buffer, aSize + 1);
    FillChar(FieldBuffers[aIndex].Buffer^, aSize + 1, 0);
    Define := nil;
    Check(OCIDefineByPos(FOciStmt, Define, FErrors, aIndex + 1, FieldBuffers[aIndex].Buffer, aSize + 1, SQLT_STR,
      @FieldBuffers[aIndex].Ind, nil, nil, OCI_DEFAULT));
  end;
end;

procedure TOracleTextConnection.AddFieldDefs(aCursor: TSQLCursor; aFieldDefs: TFieldDefs);
var
  Cursor: TCursorAccess;
  Param: POCIParam;
  Kind: ub2;
  Size: ub4;
  i, Bytes: Integer;
begin
  inherited AddFieldDefs(aCursor, aFieldDefs);
  Cursor := TCursorAccess(aCursor as TOracleCursor);
  for i := 0 to aFieldDefs.Count - 1 do
  begin
    if not (aFieldDefs[i].DataType in [ftString, ftUnknown]) then Continue;
    Param := nil;
    Kind := 0;
    Size := 0;
    Check(OCIParamGet(Cursor.FOciStmt, OCI_HTYPE_STMT, FErrors, Param, i + 1));
    try
      Check(OCIAttrGet(Param, OCI_DTYPE_PARAM, @Kind, nil, OCI_ATTR_DATA_TYPE, FErrors));
      Check(OCIAttrGet(Param, OCI_DTYPE_PARAM, @Size, nil, OCI_ATTR_DATA_SIZE, FErrors));
    finally
      OCIDescriptorFree(Param, OCI_DTYPE_PARAM);
    end;

    if aFieldDefs[i].DataType = ftString then
    begin
      { LONG não informa tamanho; fica com o limite do driver. }
      if Size = 0 then Continue;
      Bytes := Size * UTF8_FACTOR;
    end
    else
      case Kind of
        TYPE_RAW: Bytes := Size * 2; // hexadecimal
        TYPE_ROWID, TYPE_ROWID_DESCRIPTOR: Bytes := 18;
        TYPE_UROWID: Bytes := 5300;
        TYPE_INTERVAL_YM, TYPE_INTERVAL_DS: Bytes := 40;
        else Bytes := 0;
      end;
    { Ler um tipo sem conversão, como XMLTYPE, derruba o cliente Oracle. }
    if Bytes = 0 then
      DatabaseErrorFmt('A coluna "%s" tem um tipo que o ExSQL não exibe. Retire-a da consulta ou converta-a em texto.',
        [aFieldDefs[i].Name], Self);
    ReadAsText(Cursor, i, Bytes);
    aFieldDefs[i].DataType := ftString;
    aFieldDefs[i].Size := Bytes;
  end;
  SetPrefetch(Cursor, PREFETCH_ROWS);
end;

end.
