unit umssqlconn;

{$mode ObjFPC}{$H+}

{ Driver SQL Server da SQLDB, com a identificação dos tipos completada. }

interface

uses
  SQLDB, DB, MSSQLConn;

type
  TMSSQLTypedConnection = class(TMSSQLConnection)
  protected
    { O driver recusa a consulta inteira ao encontrar XML ou tipos do CLR, e não
      permite completar só a lista de tipos. }
    procedure AddFieldDefs(aCursor: TSQLCursor; aFieldDefs: TFieldDefs); override;
  end;

implementation

uses
  dblib;

const
  { Assim a FreeTDS entrega XML: texto sem tamanho definido. }
  LONG_CHAR = 175;
  UNLIMITED_SIZE = $3FFFFFFF;
  { Até aqui o driver pode passar por ponto flutuante sem perder algarismos. }
  MAX_FLOAT_DIGITS = 15;
  MAX_BCD_SCALE = 4;

function FieldTypeOf(aType: Integer): TFieldType;
begin
  case aType of
    SQLCHAR: Result := ftFixedChar;
    SQLVARCHAR: Result := ftString;
    SQLINT1: Result := ftWord;
    SQLINT2: Result := ftSmallint;
    SQLINT4, SQLINTN: Result := ftInteger;
    SYBINT8: Result := ftLargeint;
    SQLFLT4, SQLFLT8, SQLFLTN: Result := ftFloat;
    SQLMONEY4, SQLMONEY, SQLMONEYN: Result := ftCurrency;
    SYBMSDATE: Result := ftDate;
    SYBMSTIME: Result := ftTime;
    SQLDATETIM4, SQLDATETIME, SQLDATETIMN, SYBMSDATETIME2, SYBMSDATETIMEOFFSET: Result := ftDateTime;
    SQLTEXT, SYBMSXML, LONG_CHAR: Result := ftMemo;
    SQLDECIMAL, SQLNUMERIC: Result := ftBCD;
    SQLBIT: Result := ftBoolean;
    SQLBINARY: Result := ftBytes;
    SQLVARBINARY: Result := ftVarBytes;
    SYBUNIQUE: Result := ftGuid;
    { Imagens, sql_variant, hierarchyid, geometry e geography: bytes. }
    else Result := ftBlob;
  end;
end;

procedure TMSSQLTypedConnection.AddFieldDefs(aCursor: TSQLCursor; aFieldDefs: TFieldDefs);
var
  Process: PDBPROCESS;
  Column: DBCOL;
  Kind: TFieldType;
  Title: String;
  i, Size: Integer;
begin
  Process := PDBPROCESS(GetHandle);
  FillChar(Column, SizeOf(Column), 0);
  Column.SizeOfStruct := SizeOf(Column);
  for i := 1 to dbnumcols(Process) do
  begin
    if dbtablecolinfo(Process, i, @Column) = FAIL then Continue;
    Title := Column.Name;
    Kind := FieldTypeOf(Column.Typ);
    Size := 0;
    case Kind of
      ftString, ftFixedChar:
        if Column.MaxLength >= UNLIMITED_SIZE then
          Kind := ftMemo
        else
          Size := Column.MaxLength;
      ftBytes, ftVarBytes:
        if Column.MaxLength >= UNLIMITED_SIZE then
          Kind := ftBlob
        else
          Size := Column.MaxLength;
      ftBCD:
        begin
          Size := Column.Scale;
          if (Column.Scale > MAX_BCD_SCALE) or (Column.Precision > MAX_FLOAT_DIGITS) then
            Kind := ftFMTBcd;
        end;
      ftGuid: Size := 38;
      ftInteger:
        if Column.Identity then Kind := ftAutoInc;
    end;
    AddFieldDef(aFieldDefs, i, Title, Kind, Size, Column.Precision, True,
      (Column.Null = 0) and not Column.Identity, Column.Updatable = 0);
  end;
end;

end.
