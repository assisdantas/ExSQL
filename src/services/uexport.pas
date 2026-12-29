unit uexport;

{$mode ObjFPC}{$H+}

{ Exportação de linhas para arquivo, uma por vez. O arquivo só recebe o nome
  definitivo em Save: uma exportação interrompida não estraga o que já existia. }

interface

uses
  Classes, SysUtils, DB, udbtypes, uqueryexec;

type
  TExportFormat = (efCSV, efJSON, efXLSX, efHTML, efXML, efSQL);

  TExportOptions = record
    Format: TExportFormat;
    Separator: Char;          // CSV
    DecimalComma: Boolean;    // CSV
    Header: Boolean;          // CSV
    Mark: Boolean;            // CSV: marca de UTF-8 no início
    DBType: TDBType;          // SQL INSERT
    TableName: String;        // SQL INSERT, já delimitado
  end;

const
  FORMAT_NAMES: array[TExportFormat] of String = ('CSV', 'JSON', 'Excel (XLSX)', 'HTML', 'XML', 'SQL INSERT');
  FORMAT_EXTENSIONS: array[TExportFormat] of String = ('csv', 'json', 'xlsx', 'html', 'xml', 'sql');

type
  TFileExporter = class(TRowSink)
  private
    FFileName, FTempName: String;
    FFile: TFileStream;
    FBuffer: String;
    FSaved: Boolean;
  protected
    FOptions: TExportOptions;
    FColumns: TResultColumns;
    FCount: Int64;
    FWarning: String;
    procedure OpenFile(const aFileName: String);
    procedure CloseFile;
    procedure Put(const aText: String);
    procedure WriteHeader; virtual; abstract;
    procedure WriteFooter; virtual; abstract;
    property TempName: String read FTempName;
  public
    constructor Create(const aFileName: String; const aOptions: TExportOptions); virtual;
    { Sem Save, apaga o que foi gravado. }
    destructor Destroy; override;
    procedure BeginRows(const aColumns: TResultColumns); override;
    procedure WriteRow(aFields: TFields); override;
    procedure EndRows; override;
    procedure Save;
    property FileName: String read FFileName;
    property Count: Int64 read FCount;
    { Perda inevitável no formato escolhido, ou ''. }
    property Warning: String read FWarning;
  end;

function DefaultExportOptions: TExportOptions;
function CreateExporter(const aFileName: String; const aOptions: TExportOptions): TFileExporter;
{ Tabela de uma consulta simples, como foi escrita; '' se houver mais de uma. }
function GuessTableName(const aSQL: String; aType: TDBType): String;

implementation

uses
  StrUtils, FmtBCD, zipper, usqltext, uconnfactory;

const
  BUFFER_SIZE = 65536;
  REPLACEMENT = #$EF#$BF#$BD;

var
  Plain: TFormatSettings;

function DefaultExportOptions: TExportOptions;
begin
  Result := Default(TExportOptions);
  Result.Separator := ';';
  Result.DecimalComma := True;
  Result.Header := True;
  Result.Mark := True;
end;

{ --------------------------------------------------------------- Valores }

function IsNumber(aKind: TFieldType): Boolean;
begin
  Result := aKind in [ftSmallint, ftInteger, ftWord, ftLargeint, ftFloat, ftCurrency, ftBCD, ftFMTBcd, ftAutoInc];
end;

function IsBinary(aKind: TFieldType): Boolean;
begin
  Result := aKind in [ftBlob, ftBytes, ftVarBytes];
end;

{ Número com ponto decimal e sem separador de milhar. }
function NumberText(aField: TField; aKind: TFieldType): String;
var
  Number, Check: Double;
begin
  case aKind of
    ftFMTBcd: Result := BCDToStr(aField.AsBCD, Plain);
    ftBCD, ftCurrency: Result := CurrToStr(aField.AsCurrency, Plain);
    ftFloat:
      begin
        Number := aField.AsFloat;
        Result := FloatToStrF(Number, ffGeneral, 15, 0, Plain);
        { Só usa mais algarismos quando 15 não bastam para recuperar o valor. }
        if not TryStrToFloat(Result, Check, Plain) or (Check <> Number) then
          Result := FloatToStrF(Number, ffGeneral, 17, 0, Plain);
      end;
    ftLargeint: Result := IntToStr(aField.AsLargeInt);
    else Result := IntToStr(aField.AsInteger);
  end;
end;

{ NaN e infinito não têm representação numérica nos formatos de saída. }
function IsFinite(const aNumber: String): Boolean;
begin
  Result := (aNumber <> '') and not (aNumber[Length(aNumber)] in ['A'..'Z', 'a'..'z']);
end;

function DateText(aValue: TDateTime; aKind: TFieldType; const aSeparator: String): String;
var
  Hours: String;
begin
  Hours := 'hh":"nn":"ss';
  if FormatDateTime('zzz', aValue) <> '000' then Hours := Hours + '"."zzz';
  case aKind of
    ftDate: Result := FormatDateTime('yyyy"-"mm"-"dd', aValue);
    ftTime: Result := FormatDateTime(Hours, aValue);
    else Result := FormatDateTime('yyyy"-"mm"-"dd"' + aSeparator + '"' + Hours, aValue);
  end;
end;

function HexText(aField: TField): String;
const
  DIGITS: array[0..15] of Char = '0123456789ABCDEF';
var
  Data: TBytes;
  i: Integer;
begin
  Data := aField.AsBytes;
  Result := '';
  SetLength(Result, Length(Data) * 2);
  for i := 0 to High(Data) do
  begin
    Result[i * 2 + 1] := DIGITS[Data[i] shr 4];
    Result[i * 2 + 2] := DIGITS[Data[i] and 15];
  end;
end;

function StringValue(aField: TField; aKind: TFieldType): String;
begin
  if aKind in [ftWideString, ftWideMemo] then
    Result := UTF8Encode(aField.AsUnicodeString)
  else
    Result := aField.AsString;
  { O texto já é UTF-8; sem isto, juntá-lo a outros poderia convertê-lo. }
  SetCodePage(RawByteString(Result), CP_UTF8, False);
end;

function ValueText(aField: TField; aKind: TFieldType): String;
begin
  if IsNumber(aKind) then
    Result := NumberText(aField, aKind)
  else if IsBinary(aKind) then
    Result := HexText(aField)
  else if aKind in [ftDate, ftTime, ftDateTime] then
    Result := DateText(aField.AsDateTime, aKind, ' ')
  else if aKind = ftBoolean then
    Result := IfThen(aField.AsBoolean, 'true', 'false')
  else
    Result := StringValue(aField, aKind);
end;

{ Serve a HTML e XML. Os caracteres de controle não existem em XML. }
function EscapeMarkup(const aText: String): String;
var
  i, First: Integer;
  Piece: String;
begin
  Result := '';
  First := 1;
  for i := 1 to Length(aText) do
  begin
    case aText[i] of
      '&': Piece := '&amp;';
      '<': Piece := '&lt;';
      '>': Piece := '&gt;';
      '"': Piece := '&quot;';
      #13: Piece := '&#13;';
      #0..#8, #11, #12, #14..#31: Piece := REPLACEMENT;
      else Continue;
    end;
    Result := Result + Copy(aText, First, i - First) + Piece;
    First := i + 1;
  end;
  if First = 1 then
    Result := aText
  else
    Result := Result + Copy(aText, First, MaxInt);
end;

{ -------------------------------------------------------------- Arquivo }

constructor TFileExporter.Create(const aFileName: String; const aOptions: TExportOptions);
var
  i: Integer;
begin
  inherited Create;
  FFileName := aFileName;
  FOptions := aOptions;
  i := 0;
  repeat
    Inc(i);
    FTempName := Format('%s.%d.part', [aFileName, i]);
  until not FileExists(FTempName);
  { Aberto já aqui para que uma pasta sem permissão seja avisada na hora. }
  OpenFile(FTempName);
end;

destructor TFileExporter.Destroy;
begin
  FreeAndNil(FFile);
  if not FSaved and (FTempName <> '') then SysUtils.DeleteFile(FTempName);
  inherited Destroy;
end;

procedure TFileExporter.OpenFile(const aFileName: String);
begin
  FFile := TFileStream.Create(aFileName, fmCreate);
end;

procedure TFileExporter.Put(const aText: String);
begin
  FBuffer := FBuffer + aText;
  if Length(FBuffer) < BUFFER_SIZE then Exit;
  FFile.WriteBuffer(FBuffer[1], Length(FBuffer));
  FBuffer := '';
end;

procedure TFileExporter.CloseFile;
begin
  if FBuffer <> '' then FFile.WriteBuffer(FBuffer[1], Length(FBuffer));
  FBuffer := '';
  FreeAndNil(FFile);
end;

procedure TFileExporter.BeginRows(const aColumns: TResultColumns);
begin
  FColumns := aColumns;
  WriteHeader;
end;

procedure TFileExporter.WriteRow(aFields: TFields);
begin
  Inc(FCount);
end;

procedure TFileExporter.EndRows;
begin
  WriteFooter;
  if Assigned(FFile) then CloseFile;
end;

procedure TFileExporter.Save;
begin
  if FileExists(FFileName) and not SysUtils.DeleteFile(FFileName) then
    raise Exception.Create('Não foi possível substituir "' + FFileName + '". Verifique se o arquivo está aberto em outro programa.');
  if not RenameFile(FTempName, FFileName) then
    raise Exception.Create('Não foi possível gravar "' + FFileName + '".');
  FSaved := True;
end;

{ ------------------------------------------------------------------ CSV }

type
  TCSVExporter = class(TFileExporter)
  private
    function Quote(const aText: String): String;
  protected
    procedure WriteHeader; override;
    procedure WriteFooter; override;
  public
    procedure WriteRow(aFields: TFields); override;
  end;

function TCSVExporter.Quote(const aText: String): String;
begin
  Result := aText;
  { As aspas distinguem um texto vazio de NULL. }
  if (Result = '') or (Pos(FOptions.Separator, Result) > 0) or (Pos('"', Result) > 0) or (Pos(#13, Result) > 0) or
     (Pos(#10, Result) > 0) or (Result[1] = ' ') or (Result[Length(Result)] = ' ') then
    Result := '"' + StringReplace(Result, '"', '""', [rfReplaceAll]) + '"';
end;

procedure TCSVExporter.WriteHeader;
var
  i: Integer;
begin
  if FOptions.Mark then Put(#$EF#$BB#$BF);
  if not FOptions.Header then Exit;
  for i := 0 to High(FColumns) do
  begin
    if i > 0 then Put(FOptions.Separator);
    Put(Quote(FColumns[i].Name));
  end;
  Put(#13#10);
end;

procedure TCSVExporter.WriteRow(aFields: TFields);
var
  i: Integer;
  Content: String;
begin
  inherited WriteRow(aFields);
  for i := 0 to High(FColumns) do
  begin
    if i > 0 then Put(FOptions.Separator);
    if aFields[i].IsNull then Continue;
    Content := ValueText(aFields[i], FColumns[i].Kind);
    if FOptions.DecimalComma and IsNumber(FColumns[i].Kind) then
      Content := StringReplace(Content, '.', ',', []);
    Put(Quote(Content));
  end;
  Put(#13#10);
end;

procedure TCSVExporter.WriteFooter;
begin
end;

{ ----------------------------------------------------------------- JSON }

type
  TJSONExporter = class(TFileExporter)
  private
    FNames: array of String;
  protected
    procedure WriteHeader; override;
    procedure WriteFooter; override;
  public
    procedure WriteRow(aFields: TFields); override;
  end;

function JSONText(const aText: String): String;
var
  i, First: Integer;
  Piece: String;
begin
  Result := '"';
  First := 1;
  for i := 1 to Length(aText) do
  begin
    case aText[i] of
      '"': Piece := '\"';
      '\': Piece := '\\';
      #10: Piece := '\n';
      #13: Piece := '\r';
      #9: Piece := '\t';
      #0..#8, #11, #12, #14..#31: Piece := '\u' + IntToHex(Ord(aText[i]), 4);
      else Continue;
    end;
    Result := Result + Copy(aText, First, i - First) + Piece;
    First := i + 1;
  end;
  Result := Result + Copy(aText, First, MaxInt) + '"';
end;

procedure TJSONExporter.WriteHeader;
var
  i: Integer;
begin
  SetLength(FNames, Length(FColumns));
  for i := 0 to High(FColumns) do
    FNames[i] := JSONText(FColumns[i].Name) + ': ';
  Put('[');
end;

procedure TJSONExporter.WriteRow(aFields: TFields);
var
  i: Integer;
  Content: String;
begin
  inherited WriteRow(aFields);
  if FCount > 1 then Put(',');
  Put(#10'  {');
  for i := 0 to High(FColumns) do
  begin
    if i > 0 then Put(', ');
    Put(FNames[i]);
    if aFields[i].IsNull then
      Put('null')
    else if FColumns[i].Kind = ftDateTime then
      Put(JSONText(DateText(aFields[i].AsDateTime, ftDateTime, 'T')))
    else
    begin
      Content := ValueText(aFields[i], FColumns[i].Kind);
      if (FColumns[i].Kind = ftBoolean) or (IsNumber(FColumns[i].Kind) and IsFinite(Content)) then
        Put(Content)
      else
        Put(JSONText(Content));
    end;
  end;
  Put('}');
end;

procedure TJSONExporter.WriteFooter;
begin
  Put(#10']'#10);
end;

{ ----------------------------------------------------------------- HTML }

type
  THTMLExporter = class(TFileExporter)
  protected
    procedure WriteHeader; override;
    procedure WriteFooter; override;
  public
    procedure WriteRow(aFields: TFields); override;
  end;

procedure THTMLExporter.WriteHeader;
var
  i: Integer;
begin
  Put('<!DOCTYPE html>'#10'<html lang="pt-BR">'#10'<head>'#10'<meta charset="utf-8">'#10'<title>Resultado</title>'#10 +
    '<style>'#10'body { font-family: sans-serif; font-size: 14px; }'#10'table { border-collapse: collapse; }'#10 +
    'th, td { border: 1px solid #ccc; padding: 4px 8px; text-align: left; vertical-align: top; white-space: pre-wrap; }'#10 +
    'th { background: #eee; position: sticky; top: 0; }'#10'.n { text-align: right; }'#10 +
    '.nulo { color: #767676; font-style: italic; }'#10'</style>'#10'</head>'#10'<body>'#10'<table>'#10'<thead><tr>');
  for i := 0 to High(FColumns) do
    Put('<th>' + EscapeMarkup(FColumns[i].Name) + '</th>');
  Put('</tr></thead>'#10'<tbody>'#10);
end;

procedure THTMLExporter.WriteRow(aFields: TFields);
var
  i: Integer;
begin
  inherited WriteRow(aFields);
  Put('<tr>');
  for i := 0 to High(FColumns) do
    if aFields[i].IsNull then
      Put('<td class="nulo">NULL</td>')
    else if IsNumber(FColumns[i].Kind) then
      Put('<td class="n">' + ValueText(aFields[i], FColumns[i].Kind) + '</td>')
    else
      Put('<td>' + EscapeMarkup(ValueText(aFields[i], FColumns[i].Kind)) + '</td>');
  Put('</tr>'#10);
end;

procedure THTMLExporter.WriteFooter;
begin
  Put('</tbody>'#10'</table>'#10'</body>'#10'</html>'#10);
end;

{ ------------------------------------------------------------------ XML }

type
  { O nome da coluna vai em um atributo, pois pode não ser um nome válido de
    elemento. }
  TXMLExporter = class(TFileExporter)
  protected
    procedure WriteHeader; override;
    procedure WriteFooter; override;
  public
    procedure WriteRow(aFields: TFields); override;
  end;

procedure TXMLExporter.WriteHeader;
begin
  Put('<?xml version="1.0" encoding="UTF-8"?>'#10'<resultado>'#10);
end;

procedure TXMLExporter.WriteRow(aFields: TFields);
var
  i: Integer;
begin
  inherited WriteRow(aFields);
  Put('  <linha>'#10);
  for i := 0 to High(FColumns) do
  begin
    Put('    <campo nome="' + EscapeMarkup(FColumns[i].Name) + '"');
    if aFields[i].IsNull then
      Put(' nulo="true"/>'#10)
    else if FColumns[i].Kind = ftDateTime then
      Put('>' + DateText(aFields[i].AsDateTime, ftDateTime, 'T') + '</campo>'#10)
    else
      Put('>' + EscapeMarkup(ValueText(aFields[i], FColumns[i].Kind)) + '</campo>'#10);
  end;
  Put('  </linha>'#10);
end;

procedure TXMLExporter.WriteFooter;
begin
  Put('</resultado>'#10);
end;

{ ----------------------------------------------------------- SQL INSERT }

type
  TInsertExporter = class(TFileExporter)
  private
    FPrefix: String;
    function Literal(aField: TField; aKind: TFieldType): String;
  protected
    procedure WriteHeader; override;
    procedure WriteFooter; override;
  public
    procedure WriteRow(aFields: TFields); override;
  end;

procedure TInsertExporter.WriteHeader;
var
  i: Integer;
begin
  FPrefix := 'INSERT INTO ' + FOptions.TableName + ' (';
  for i := 0 to High(FColumns) do
  begin
    if i > 0 then FPrefix := FPrefix + ', ';
    FPrefix := FPrefix + QuoteIdentifier(FOptions.DBType, FColumns[i].Name);
  end;
  FPrefix := FPrefix + ') VALUES (';
end;

function TInsertExporter.Literal(aField: TField; aKind: TFieldType): String;
const
  ODBC_MARKS: array[Boolean] of String = ('ts', 'd');
begin
  if aField.IsNull then Exit('NULL');
  if IsBinary(aKind) then
  begin
    Result := HexText(aField);
    case FOptions.DBType of
      dbPostgres: Result := '''\x' + Result + '''';
      dbOracle: Result := 'HEXTORAW(''' + Result + ''')';
      dbMSSQL, dbODBC: Result := '0x' + Result;
      else Result := 'X''' + Result + '''';
    end;
    Exit;
  end;
  if aKind = ftBoolean then
  begin
    if FOptions.DBType in [dbPostgres, dbFirebird] then
      Exit(IfThen(aField.AsBoolean, 'TRUE', 'FALSE'));
    Exit(IfThen(aField.AsBoolean, '1', '0'));
  end;
  if IsNumber(aKind) then
  begin
    Result := NumberText(aField, aKind);
    if not IsFinite(Result) then Result := '''' + Result + '''';
    Exit;
  end;
  if aKind in [ftDate, ftTime, ftDateTime] then
  begin
    Result := '''' + DateText(aField.AsDateTime, aKind, ' ') + '''';
    case FOptions.DBType of
      dbOracle:
        if aKind <> ftTime then
          Result := IfThen(aKind = ftDate, 'DATE ', 'TIMESTAMP ') + Result;
      { Estas formas não dependem do idioma da sessão. }
      dbMSSQL:
        if aKind = ftDate then
          Result := '''' + FormatDateTime('yyyymmdd', aField.AsDateTime) + ''''
        else if aKind = ftDateTime then
          Result := '''' + DateText(aField.AsDateTime, aKind, 'T') + '''';
      dbODBC:
        if aKind = ftTime then
          Result := '{t ' + Result + '}'
        else
          Result := '{' + ODBC_MARKS[aKind = ftDate] + ' ' + Result + '}';
    end;
    Exit;
  end;
  Result := StringReplace(StringValue(aField, aKind), '''', '''''', [rfReplaceAll]);
  if FOptions.DBType in [dbMySQL, dbMariaDB] then
    Result := StringReplace(Result, '\', '\\', [rfReplaceAll]);
  Result := '''' + Result + '''';
  if FOptions.DBType = dbMSSQL then Result := 'N' + Result;
end;

procedure TInsertExporter.WriteRow(aFields: TFields);
var
  i: Integer;
begin
  inherited WriteRow(aFields);
  Put(FPrefix);
  for i := 0 to High(FColumns) do
  begin
    if i > 0 then Put(', ');
    Put(Literal(aFields[i], FColumns[i].Kind));
  end;
  Put(');'#13#10);
end;

procedure TInsertExporter.WriteFooter;
begin
end;

{ ----------------------------------------------------------------- XLSX }

type
  TXLSXExporter = class(TFileExporter)
  private
    FSheets: TStringList;
    FSheetRow: Integer;
    FLetters: array of String;
    FCutTexts: Int64;
    procedure BeginSheet;
    procedure EndSheet;
    procedure PutText(const aCell, aText: String; aStyle: Integer);
  protected
    procedure WriteHeader; override;
    procedure WriteFooter; override;
  public
    constructor Create(const aFileName: String; const aOptions: TExportOptions); override;
    destructor Destroy; override;
    procedure WriteRow(aFields: TFields); override;
  end;

const
  { Limites do Excel. }
  MAX_SHEET_ROWS = 1048576;
  MAX_SHEET_COLUMNS = 16384;
  MAX_CELL_TEXT = 32767;
  MAX_NUMBER_DIGITS = 15;
  { Antes de 01/03/1900 o calendário do Excel é diferente. }
  FIRST_SHEET_DATE = 61;

  STYLE_DATE = 1;
  STYLE_DATETIME = 2;
  STYLE_TIME = 3;
  STYLE_HEADER = 4;
  XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10;
  MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  PACKAGE_NS = 'http://schemas.openxmlformats.org/package/2006/';

constructor TXLSXExporter.Create(const aFileName: String; const aOptions: TExportOptions);
begin
  FSheets := TStringList.Create;
  inherited Create(aFileName, aOptions);
end;

destructor TXLSXExporter.Destroy;
var
  i: Integer;
begin
  FreeAndNil(FFile);
  if Assigned(FSheets) then
    for i := 0 to FSheets.Count - 1 do
      SysUtils.DeleteFile(FSheets[i]);
  FSheets.Free;
  inherited Destroy;
end;

procedure TXLSXExporter.PutText(const aCell, aText: String; aStyle: Integer);
var
  Content: String;
  Units: UnicodeString;
begin
  Content := aText;
  { O limite é em caracteres; em bytes nunca é menor. }
  if Length(Content) > MAX_CELL_TEXT then
  begin
    Units := UTF8Decode(Content);
    if Length(Units) > MAX_CELL_TEXT then
    begin
      Inc(FCutTexts);
      SetLength(Units, MAX_CELL_TEXT);
      if (Units[MAX_CELL_TEXT] >= #$D800) and (Units[MAX_CELL_TEXT] <= #$DBFF) then
        SetLength(Units, MAX_CELL_TEXT - 1);
      Content := UTF8Encode(Units);
    end;
  end;
  Put('<c r="' + aCell + '" t="inlineStr"');
  if aStyle > 0 then Put(' s="' + IntToStr(aStyle) + '"');
  Put('><is><t xml:space="preserve">' + EscapeMarkup(Content) + '</t></is></c>');
end;

procedure TXLSXExporter.BeginSheet;
var
  i: Integer;
begin
  FSheets.Add(Format('%s.%d', [TempName, FSheets.Count + 1]));
  OpenFile(FSheets[FSheets.Count - 1]);
  Put(XML_HEADER + '<worksheet xmlns="' + MAIN_NS + '"><sheetViews><sheetView workbookViewId="0">' +
    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="15"/><cols>');
  for i := 0 to High(FColumns) do
    Put(Format('<col min="%d" max="%0:d" width="%d" customWidth="1"/>', [i + 1, 18]));
  Put('</cols><sheetData><row r="1">');
  for i := 0 to High(FColumns) do
    PutText(FLetters[i] + '1', FColumns[i].Name, STYLE_HEADER);
  Put('</row>');
  FSheetRow := 1;
end;

procedure TXLSXExporter.EndSheet;
begin
  Put('</sheetData></worksheet>');
  CloseFile;
end;

procedure TXLSXExporter.WriteHeader;
var
  i, Number: Integer;
begin
  if Length(FColumns) > MAX_SHEET_COLUMNS then
    raise Exception.CreateFmt('O Excel aceita no máximo %d colunas.', [MAX_SHEET_COLUMNS]);
  SetLength(FLetters, Length(FColumns));
  for i := 0 to High(FColumns) do
  begin
    FLetters[i] := '';
    Number := i + 1;
    while Number > 0 do
    begin
      FLetters[i] := Chr(Ord('A') + (Number - 1) mod 26) + FLetters[i];
      Number := (Number - 1) div 26;
    end;
  end;
  { O arquivo temporário principal recebe o pacote compactado no fim. }
  CloseFile;
  BeginSheet;
end;

function SignificantDigits(const aNumber: String): Integer;
var
  i: Integer;
begin
  Result := 0;
  for i := 1 to Length(aNumber) do
    case aNumber[i] of
      '0': if Result > 0 then Inc(Result);
      '1'..'9': Inc(Result);
      'E', 'e': Break;
    end;
end;

procedure TXLSXExporter.WriteRow(aFields: TFields);
var
  i: Integer;
  Cell, Content: String;
  Kind: TFieldType;
  Moment: TDateTime;
begin
  inherited WriteRow(aFields);
  if FSheetRow = MAX_SHEET_ROWS then
  begin
    EndSheet;
    BeginSheet;
  end;
  Inc(FSheetRow);
  Put('<row r="' + IntToStr(FSheetRow) + '">');
  for i := 0 to High(FColumns) do
  begin
    if aFields[i].IsNull then Continue;
    Cell := FLetters[i] + IntToStr(FSheetRow);
    Kind := FColumns[i].Kind;
    if Kind = ftBoolean then
    begin
      Put('<c r="' + Cell + '" t="b"><v>' + IfThen(aFields[i].AsBoolean, '1', '0') + '</v></c>');
      Continue;
    end;
    if Kind in [ftDate, ftTime, ftDateTime] then
    begin
      Moment := aFields[i].AsDateTime;
      if Kind = ftTime then Moment := Abs(Frac(Moment));
      if (Kind = ftTime) or (Moment >= FIRST_SHEET_DATE) then
      begin
        Content := IntToStr(STYLE_DATETIME);
        if Kind = ftDate then Content := IntToStr(STYLE_DATE);
        if Kind = ftTime then Content := IntToStr(STYLE_TIME);
        Put('<c r="' + Cell + '" s="' + Content + '"><v>' + FloatToStrF(Double(Moment), ffGeneral, 15, 0, Plain) + '</v></c>');
        Continue;
      end;
    end;
    Content := ValueText(aFields[i], Kind);
    { Além de 15 algarismos o Excel arredonda; como texto, nada se perde. }
    if IsNumber(Kind) and IsFinite(Content) and
       ((Kind = ftFloat) or (SignificantDigits(Content) <= MAX_NUMBER_DIGITS)) then
      Put('<c r="' + Cell + '"><v>' + Content + '</v></c>')
    else
      PutText(Cell, Content, 0);
  end;
  Put('</row>');
end;

procedure TXLSXExporter.WriteFooter;
var
  Zip: TZipper;
  Parts: TStringList;
  Sheets, Links, Types: String;
  i: Integer;

  procedure AddPart(const aName, aText: String);
  begin
    Parts.AddObject(aName, TStringStream.Create(XML_HEADER + aText));
  end;

begin
  EndSheet;
  Sheets := '';
  Links := '';
  Types := '';
  for i := 1 to FSheets.Count do
  begin
    Sheets := Sheets + Format('<sheet name="Resultado%s" sheetId="%d" r:id="rId%1:d"/>', [IfThen(i > 1, ' ' + IntToStr(i), ''), i]);
    Links := Links + Format('<Relationship Id="rId%d" Type="%s/worksheet" Target="worksheets/sheet%0:d.xml"/>', [i, REL_NS]);
    Types := Types + Format('<Override PartName="/xl/worksheets/sheet%d.xml" ' +
      'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>', [i]);
  end;
  Links := Links + Format('<Relationship Id="rId%d" Type="%s/styles" Target="styles.xml"/>', [FSheets.Count + 1, REL_NS]);

  Zip := TZipper.Create;
  Parts := TStringList.Create;
  try
    Parts.OwnsObjects := True;
    AddPart('[Content_Types].xml', '<Types xmlns="' + PACKAGE_NS + 'content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ' +
      'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      Types + '</Types>');
    AddPart('_rels/.rels', '<Relationships xmlns="' + PACKAGE_NS + 'relationships"><Relationship Id="rId1" Type="' + REL_NS +
      '/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    AddPart('xl/workbook.xml', '<workbook xmlns="' + MAIN_NS + '" xmlns:r="' + REL_NS + '"><sheets>' + Sheets + '</sheets></workbook>');
    AddPart('xl/_rels/workbook.xml.rels', '<Relationships xmlns="' + PACKAGE_NS + 'relationships">' + Links + '</Relationships>');
    AddPart('xl/styles.xml', '<styleSheet xmlns="' + MAIN_NS + '"><numFmts count="3">' +
      '<numFmt numFmtId="164" formatCode="yyyy\-mm\-dd"/><numFmt numFmtId="165" formatCode="yyyy\-mm\-dd\ hh:mm:ss"/>' +
      '<numFmt numFmtId="166" formatCode="hh:mm:ss"/></numFmts>' +
      '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
      '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
      '<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>');
    Zip.FileName := TempName;
    for i := 0 to Parts.Count - 1 do
      Zip.Entries.AddFileEntry(TStream(Parts.Objects[i]), Parts[i]);
    for i := 0 to FSheets.Count - 1 do
      Zip.Entries.AddFileEntry(FSheets[i], Format('xl/worksheets/sheet%d.xml', [i + 1]));
    Zip.ZipAllFiles;
  finally
    Zip.Free;
    Parts.Free;
  end;
  if FCutTexts > 0 then
    FWarning := Format('%d texto(s) foram cortados em %d caracteres, o limite de uma célula do Excel.', [FCutTexts, MAX_CELL_TEXT]);
end;

{ ---------------------------------------------------------------- Geral }

function CreateExporter(const aFileName: String; const aOptions: TExportOptions): TFileExporter;
begin
  case aOptions.Format of
    efJSON: Result := TJSONExporter.Create(aFileName, aOptions);
    efXLSX: Result := TXLSXExporter.Create(aFileName, aOptions);
    efHTML: Result := THTMLExporter.Create(aFileName, aOptions);
    efXML: Result := TXMLExporter.Create(aFileName, aOptions);
    efSQL: Result := TInsertExporter.Create(aFileName, aOptions);
    else Result := TCSVExporter.Create(aFileName, aOptions);
  end;
end;

function GuessTableName(const aSQL: String; aType: TDBType): String;
var
  Tokens: TSQLTokens;
  i, First: Integer;
begin
  Result := '';
  Tokens := TokenizeSQL(aSQL, aType);
  First := -1;
  for i := 0 to High(Tokens) do
    if (Tokens[i].Kind = tkWord) and (Tokens[i].Depth = 0) then
    begin
      if AnsiMatchStr(Tokens[i].Text, ['JOIN', 'UNION', 'EXCEPT', 'INTERSECT', 'MINUS', 'APPLY']) then Exit;
      if (Tokens[i].Text = 'FROM') and (First < 0) then First := i + 1;
    end;
  if (First < 0) or (First > High(Tokens)) or not (Tokens[First].Kind in [tkWord, tkQuoted]) then Exit;
  i := First;
  while (i + 2 <= High(Tokens)) and (Tokens[i + 1].Text = '.') and (Tokens[i + 2].Kind in [tkWord, tkQuoted]) do
    Inc(i, 2);
  { Uma função ou uma lista de tabelas. }
  if (i < High(Tokens)) and (Tokens[i + 1].Text = '(') then Exit;
  Result := Copy(aSQL, Tokens[First].Start, Tokens[i].Stop - Tokens[First].Start + 1);
  for i := i + 1 to High(Tokens) do
  begin
    if (Tokens[i].Kind = tkWord) and AnsiMatchStr(Tokens[i].Text, ['WHERE', 'GROUP', 'ORDER', 'HAVING', 'LIMIT']) then Break;
    if (Tokens[i].Text = ',') and (Tokens[i].Depth = 0) then Exit('');
  end;
end;

initialization
  Plain := DefaultFormatSettings;
  Plain.DecimalSeparator := '.';
  Plain.ThousandSeparator := #0;

end.
