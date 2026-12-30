unit test_productivity;

{$mode objfpc}{$H+}

{ Histórico, consultas salvas, snippets e exportação, sem telas. }

interface

uses
  {$IFDEF DARWIN}BaseUnix,{$ENDIF}
  Classes, fpcunit, testregistry, udbsession, uexport;

type
  TProductivityTest = class(TTestCase)
  private
    FDir: String;
    FSession: TDBSession;
    FSteps: Integer;
    procedure CheckMasked(const aSQL, aSecret: String);
    procedure CheckKept(const aSQL: String);
    function Export(aFormat: TExportFormat; const aSQL: String; aFromMemory: Boolean = False): String;
    function ReadFile(const aFileName: String): String;
    function StopAtThird: Boolean;
    procedure Contains(const aPiece, aText: String);
  protected
    procedure SetUp; override;
    procedure TearDown; override;
  published
    procedure EscondeSenhas;
    procedure MantemTextosComuns;
    procedure HistoricoGuardaTextoEResultado;
    procedure HistoricoNaoGuardaSenha;
    procedure HistoricoFiltraELimpa;
    procedure HistoricoTemRetencao;
    procedure AtualizaBancoDaVersao2;
    procedure ExcluirConexaoPreservaHistorico;
    procedure GravaFavoritasESnippets;
    procedure PreencheSnippet;
    procedure ExportaCSV;
    procedure ExportaJSON;
    procedure ExportaXMLEHTML;
    procedure ExportaXLSX;
    procedure ExportaInsertQueRecriaOsDados;
    procedure ExportacaoCanceladaNaoTocaNoArquivo;
    procedure ReconheceATabela;
  end;

implementation

uses
  SysUtils, Contnrs, DB, fpjson, jsonparser, zipper, laz2_DOM, laz2_XMLRead, uinternaldb, uconnstore, udbtypes, uqueryexec,
  usqltext, usqlsecrets, usnippets, uhistorystore, usavedsql, test_internaldb;

const
  { Tipos, aspas, acentos, quebra de linha, controle, vazio e NULL. }
  SAMPLE = 'create table a (i integer, n decimal(15,2), f float, s text, d datetime, dia date, l boolean, b blob, g bigint)';
  ROW_1 = 'insert into a values (7, 1234567.89, 0.1, ''ação "x"; <b>&'' || char(10) || ''D''''Ávila \'', ' +
    '''2024-02-29 13:14:15.120'', ''2024-02-29'', 1, x''00FF10'', 9223372036854775807)';
  ROW_2 = 'insert into a values (null, null, null, '''', null, null, 0, null, null)';

procedure TProductivityTest.SetUp;
var
  Info: TConnectionInfo;
begin
  FDir := GetTempFileName('', 'exsqlprod');
  DeleteFile(FDir);
  ForceDirectories(FDir);
  FDir := IncludeTrailingPathDelimiter(FDir);
  PrepareInternalDatabase(FDir + 'interno.db', '');
  OpenInternalDatabase(FDir + 'interno.db');
  Info := TConnectionInfo.Create;
  try
    Info.aCodType := Ord(dbSQLite3);
    Info.aDatabase := FDir + 'dados.db';
    FSession := TDBSession.Create(Info);
  finally
    Info.Free;
  end;
  FSession.Open;
  RunStatement(FSession, SAMPLE).Free;
  RunStatement(FSession, ROW_1).Free;
  RunStatement(FSession, ROW_2).Free;
  FSession.Transaction.Commit;
end;

procedure TProductivityTest.TearDown;
begin
  FSession.Free;
  CloseInternalDatabase;
  DeleteFile(FDir + 'interno.db');
  DeleteFile(FDir + 'dados.db');
  DeleteFile(FDir + 'saida');
  AssertTrue('restou arquivo temporário em ' + FDir, RemoveDir(FDir));
end;

procedure TProductivityTest.Contains(const aPiece, aText: String);
begin
  AssertTrue('"' + aPiece + '" não está em: ' + aText, Pos(aPiece, aText) > 0);
end;

function TProductivityTest.ReadFile(const aFileName: String): String;
begin
  with TStringStream.Create('') do
  try
    LoadFromFile(aFileName);
    Result := DataString;
  finally
    Free;
  end;
end;

{ Senhas }

procedure TProductivityTest.CheckMasked(const aSQL, aSecret: String);
var
  Found: Boolean;
  Content: String;
begin
  Content := MaskSecrets(aSQL, dbUnknown, Found);
  AssertTrue('senha não reconhecida: ' + aSQL, Found);
  AssertEquals('senha exposta: ' + Content, 0, Pos(aSecret, Content));
end;

procedure TProductivityTest.CheckKept(const aSQL: String);
var
  Found: Boolean;
begin
  AssertEquals(aSQL, MaskSecrets(aSQL, dbUnknown, Found));
  AssertFalse(aSQL, Found);
end;

procedure TProductivityTest.EscondeSenhas;
var
  Found: Boolean;
begin
  CheckMasked('create user u identified by ''s3gredo''', 's3gredo');
  CheckMasked('ALTER USER u IDENTIFIED BY s3gredo REPLACE antiga9 ACCOUNT UNLOCK', 's3gredo');
  CheckMasked('ALTER USER u IDENTIFIED BY s3gredo REPLACE antiga9 ACCOUNT UNLOCK', 'antiga9');
  CheckMasked('alter user u identified by "s3gredo"', 's3gredo');
  CheckMasked('create user u identified with caching_sha2_password by ''s3gredo''', 's3gredo');
  CheckMasked('create user u identified by values ''s3gredo''', 's3gredo');
  CheckMasked('create role u login password ''s3gredo''', 's3gredo');
  CheckMasked('alter role u with encrypted password /* x */ ''s3gredo''', 's3gredo');
  CheckMasked('create login u with password = N''s3gredo''', 's3gredo');
  CheckMasked('alter login u with password=''s3gredo'' old_password=''antiga9''', 'antiga9');
  CheckMasked('set password for ''u''@''%'' = ''s3gredo''', 's3gredo');
  CheckMasked('set password for u = password(''s3gredo'')', 's3gredo');
  CheckMasked('exec sp_addlogin ''u'', ''s3gredo''', 's3gredo');
  CheckMasked('update usuarios set senha = ''s3gredo'' where id = 1', 's3gredo');
  CheckMasked('select * from t where "user_password" in (''s3gredo'', ''outra8'')', 'outra8');
  CheckMasked('select dblink(''host=h password=s3gredo user=u'', ''select 1'')', 's3gredo');
  CheckMasked('select ''postgres://u:s3gredo@h/b''', 's3gredo');
  CheckMasked('-- password=s3gredo'#10'select 1', 's3gredo');
  CheckMasked('create user u password ''s3gredo', 's3gredo');
  AssertEquals('só a senha muda', 'create user u'#13#10'  identified by ''***'' -- fim'#13#10'default tablespace t',
    MaskSecrets('create user u'#13#10'  identified by ''x y'' -- fim'#13#10'default tablespace t', dbUnknown, Found));
end;

procedure TProductivityTest.MantemTextosComuns;
begin
  CheckKept('select nome, senha from usuarios where nome = ''ana''');
  CheckKept('select ''IDENTIFIED'' as x -- comentário');
  CheckKept('update t set a = ''b''; delete from t where c = ''d''');
  CheckKept('insert into t values (''http://exemplo.com/a?b=c'')');
end;

{ Histórico }

function Entry(const aSQL: String; aConn: Integer; const aSession: String; aStatus: THistoryStatus): THistoryEntry;
begin
  Result := Default(THistoryEntry);
  Result.ConnCode := aConn;
  Result.ConnName := 'Conexão ' + IntToStr(aConn);
  Result.Session := aSession;
  Result.Started := FormatDateTime('yyyy"-"mm"-"dd hh":"nn":"ss', Now);
  Result.Status := aStatus;
  Result.DurationMs := 12;
  Result.Rows := 3;
  Result.SQL := aSQL;
end;

procedure TProductivityTest.HistoricoGuardaTextoEResultado;
const
  SOURCE = '  select 1 -- comentário'#13#10'from t where s = ''á%_~'';'#13#10;
var
  Found: THistoryEntries;
  Item: THistoryEntry;
begin
  Item := Entry(SOURCE, 1, 'aba', hsError);
  Item.ErrorText := 'no such table: t';
  AddHistoryEntry(Item);
  Found := LoadHistory(Default(THistoryFilter), 10);
  AssertEquals(1, Length(Found));
  AssertEquals(SOURCE, LoadHistoryText(Found[0].Code));
  AssertTrue(Found[0].Status = hsError);
  AssertEquals('no such table: t', Found[0].ErrorText);
  AssertEquals(12, Found[0].DurationMs);
  AssertEquals(3, Found[0].Rows);
  AssertEquals('Conexão 1', Found[0].ConnName);
  AssertTrue(Found[0].Change = hcNone);

  { O começo mostrado na lista não pode cortar uma letra acentuada. }
  AddHistoryEntry(Entry(StringReplace(StringOfChar('x', 5000), 'x', 'ç', [rfReplaceAll]), 1, 'aba', hsSuccess));
  Found := LoadHistory(Default(THistoryFilter), 1);
  AssertEquals(PREVIEW_LENGTH, Length(UTF8Decode(Found[0].SQL)));
  AssertEquals(10000, Length(LoadHistoryText(Found[0].Code)));

  AddHistoryEntry(Entry(StringOfChar('x', MAX_HISTORY_TEXT + 1), 1, 'aba', hsSuccess));
  Found := LoadHistory(Default(THistoryFilter), 1);
  AssertTrue('texto grande é marcado como incompleto', Found[0].Change = hcTruncated);
end;

procedure TProductivityTest.HistoricoNaoGuardaSenha;
var
  Item: THistoryEntry;
  Found: THistoryEntries;
begin
  Item := Entry('create user u identified by ''s3gredo''', 1, 'aba', hsError);
  Item.ErrorText := 'syntax error near "s3gredo"';
  AddHistoryEntry(Item);
  Found := LoadHistory(Default(THistoryFilter), 10);
  AssertTrue(Found[0].Change = hcMasked);
  CloseInternalDatabase;
  AssertEquals('a senha não pode estar no arquivo', 0, Pos('s3gredo', ReadFile(FDir + 'interno.db')));
end;

procedure TProductivityTest.HistoricoFiltraELimpa;
var
  Filter: THistoryFilter;
begin
  AddHistoryEntry(Entry('select 100%', 1, 'x', hsSuccess));
  AddHistoryEntry(Entry('select 1000', 1, 'y', hsError));
  AddHistoryEntry(Entry('SELECT outra', 2, 'z', hsSuccess));
  Filter := Default(THistoryFilter);
  AssertEquals(3, Length(LoadHistory(Filter, 10)));
  AssertEquals('mais recente primeiro', 'SELECT outra', LoadHistory(Filter, 1)[0].SQL);
  Filter.Text := '100%';
  AssertEquals('% é texto, não curinga', 1, Length(LoadHistory(Filter, 10)));
  Filter.Text := 'select';
  AssertEquals('não diferencia maiúsculas', 3, Length(LoadHistory(Filter, 10)));
  Filter.Status := hsError;
  AssertEquals(1, Length(LoadHistory(Filter, 10)));
  Filter := Default(THistoryFilter);
  Filter.Session := 'x';
  AssertEquals(1, Length(LoadHistory(Filter, 10)));
  ClearHistory(Filter);
  Filter.Session := '';
  Filter.ConnCode := 1;
  AssertEquals('só a aba foi limpa', 1, Length(LoadHistory(Filter, 10)));
  ClearHistory(Filter);
  Filter.ConnCode := 0;
  AssertEquals('só a conexão foi limpa', 1, Length(LoadHistory(Filter, 10)));
  DeleteHistoryEntry(LoadHistory(Filter, 1)[0].Code);
  AssertEquals(0, Length(LoadHistory(Filter, 10)));
end;

procedure TProductivityTest.HistoricoTemRetencao;
var
  Item: THistoryEntry;
begin
  Item := Entry('select antigo', 1, 'x', hsSuccess);
  Item.Started := FormatDateTime('yyyy"-"mm"-"dd hh":"nn":"ss', Now - 31);
  AddHistoryEntry(Item);
  AddHistoryEntry(Entry('select novo', 1, 'x', hsSuccess));
  PurgeHistory(0);
  AssertEquals(2, Length(LoadHistory(Default(THistoryFilter), 10)));
  PurgeHistory(30);
  AssertEquals(1, Length(LoadHistory(Default(THistoryFilter), 10)));
  AssertEquals('select novo', LoadHistory(Default(THistoryFilter), 10)[0].SQL);
end;

procedure TProductivityTest.AtualizaBancoDaVersao2;
var
  Found: THistoryEntries;
  Items: TObjectList;
begin
  BackToVersion2;
  MainConn.ExecuteDirect('INSERT INTO connection (codconn, name, codtype) VALUES (5, ''Antiga'', 7)');
  MainConn.ExecuteDirect('INSERT INTO HISTORY (CONNNAME, SQLTEXT, EXECDATE) VALUES (''Antiga'', ''select 1'', ''31-12-2025 10:11:12'')');
  MainConn.ExecuteDirect('INSERT INTO HISTORY (CONNNAME, SQLTEXT, EXECDATE) VALUES (''Excluída'', ' +
    '''alter user u identified by s3gredo'', ''01-02-2026 10:11:12'')');
  MainConn.ExecuteDirect('PRAGMA user_version = 2');
  MainTrans.Commit;
  CloseInternalDatabase;

  OpenInternalDatabase(FDir + 'interno.db');
  Found := LoadHistory(Default(THistoryFilter), 10);
  AssertEquals(2, Length(Found));
  AssertEquals('2025-12-31 10:11:12', Found[1].Started);
  AssertEquals(5, Found[1].ConnCode);
  AssertTrue(Found[1].Status = hsSuccess);
  AssertEquals(0, Found[0].ConnCode);
  AssertTrue('senhas antigas são retiradas', Found[0].Change = hcMasked);
  Items := LoadSavedSQL(skSnippet);
  try
    AssertTrue('vem com snippets prontos', Items.Count > 0);
  finally
    Items.Free;
  end;
  CloseInternalDatabase;
  AssertEquals('nem no espaço livre do arquivo', 0, Pos('s3gredo', ReadFile(FDir + 'interno.db')));
end;

procedure TProductivityTest.ExcluirConexaoPreservaHistorico;
var
  Item: TSavedSQL;
  Items: TObjectList;
begin
  MainConn.ExecuteDirect('INSERT INTO connection (codconn, name, codtype) VALUES (5, ''A'', 6)');
  MainTrans.Commit;
  AddHistoryEntry(Entry('select 1', 5, 'x', hsSuccess));
  Item := TSavedSQL.Create;
  try
    Item.Kind := skFavorite;
    Item.Name := 'Fav';
    Item.Scope := 5;
    Item.SQL := 'select 1';
    SaveSavedSQL(Item);
  finally
    Item.Free;
  end;
  DeleteConnection(5);
  AssertEquals(0, LoadHistory(Default(THistoryFilter), 10)[0].ConnCode);
  Items := LoadSavedSQL(skFavorite);
  try
    AssertEquals(1, Items.Count);
    AssertEquals(0, TSavedSQL(Items[0]).Scope);
  finally
    Items.Free;
  end;
end;

{ Consultas salvas e snippets }

procedure TProductivityTest.GravaFavoritasESnippets;
var
  Item, Found: TSavedSQL;
  Items: TObjectList;
  Raised: Boolean;
begin
  Item := TSavedSQL.Create;
  try
    Item.Kind := skSnippet;
    Item.Name := 'Só do Oracle';
    Item.Abbreviation := 'sel';
    Item.Scope := Ord(dbOracle);
    Item.SQL := 'select :x from dual -- ação';
    SaveSavedSQL(Item);
    AssertTrue(Item.Code > 0);
    Found := FindSnippet('SEL', Ord(dbOracle));
    try
      AssertEquals('o específico tem preferência', 'select :x from dual -- ação', Found.SQL);
    finally
      Found.Free;
    end;
    Found := FindSnippet('sel', Ord(dbSQLite3));
    try
      AssertEquals(0, Found.Scope);
    finally
      Found.Free;
    end;
    AssertNull(FindSnippet('inexistente', 0));

    Item.Code := 0;
    Raised := False;
    try
      SaveSavedSQL(Item);
    except
      Raised := True;
    end;
    AssertTrue('abreviação repetida', Raised);

    Item.Kind := skFavorite;
    Item.Abbreviation := '';
    Item.Scope := 3;
    SaveSavedSQL(Item);
    Item.Name := 'Outro nome';
    SaveSavedSQL(Item);
    Items := LoadSavedSQL(skFavorite, 4);
    AssertEquals('é de outra conexão', 0, Items.Count);
    Items.Free;
    Items := LoadSavedSQL(skFavorite, 3);
    try
      AssertEquals(1, Items.Count);
      AssertEquals('Outro nome', TSavedSQL(Items[0]).Name);
    finally
      Items.Free;
    end;
    DeleteSavedSQL(Item.Code);
    Items := LoadSavedSQL(skFavorite);
    AssertEquals(0, Items.Count);
    Items.Free;
  finally
    Item.Free;
  end;
end;

procedure TProductivityTest.PreencheSnippet;
var
  Fields: TStringList;
  Caret: Integer;
  Content: String;
begin
  Fields := TStringList.Create;
  try
    ListFields('select ${c:*} from ${t} where ${cursor} and ${t}.x = $$a$$ ${aberto', Fields);
    AssertEquals(2, Fields.Count);
    AssertEquals('*', Fields.Values['c']);
    Fields.Clear;
    Fields.Add('t=a=b');
    Content := FillSnippet('select ${c:*}'#10'from ${t}'#13#10'where ${cursor};', Fields, '  ', Caret);
    AssertEquals('select *' + LineEnding + '  from a=b' + LineEnding + '  where ;', Content);
    AssertEquals(Length(Content), Caret);
    AssertEquals('$$x$$ ${', FillSnippet('$$x$$ ${', Fields, '', Caret));
    AssertEquals('sem marca, o cursor fica no fim', 9, Caret);
  finally
    Fields.Free;
  end;
end;

{ Exportação }

function TProductivityTest.Export(aFormat: TExportFormat; const aSQL: String; aFromMemory: Boolean): String;
var
  Options: TExportOptions;
  Exporter: TFileExporter;
  Item: TExecResult;
begin
  Options := DefaultExportOptions;
  Options.Format := aFormat;
  Options.DBType := dbSQLite3;
  Options.TableName := 'copia';
  Exporter := CreateExporter(FDir + 'saida', Options);
  try
    if aFromMemory then
      Item := RunStatement(FSession, aSQL)
    else
      Item := RunStatement(FSession, aSQL, 0, nil, Exporter);
    try
      if aFromMemory then
        SendRows(Item.Data, DataColumns(Item.Data), Exporter, nil)
      else
        AssertNull('as linhas não ficam na memória', Item.Data);
      AssertEquals(Exporter.Count, Item.RowsAffected);
    finally
      Item.Free;
    end;
    Exporter.Save;
  finally
    Exporter.Free;
  end;
  Result := ReadFile(FDir + 'saida');
end;

procedure TProductivityTest.ExportaCSV;
var
  Expected: String;
begin
  Expected := #$EF#$BB#$BF'i;n;f;s;d;dia;l;b;g'#13#10 +
    '7;1234567,89;0,1;"ação ""x""; <b>&'#10'D''Ávila \";2024-02-29 13:14:15.120;2024-02-29;true;00FF10;9223372036854775807'#13#10 +
    ';;;"";;;false;;'#13#10;
  AssertEquals(Expected, Export(efCSV, 'select * from a'));
  AssertEquals('o mesmo a partir da memória', Expected, Export(efCSV, 'select * from a', True));
  AssertEquals('sem linhas, só o cabeçalho', #$EF#$BB#$BF'i'#13#10, Export(efCSV, 'select i from a where 1 = 0'));
end;

procedure TProductivityTest.ExportaJSON;
var
  Data: TJSONData;
  Row: TJSONObject;
begin
  Data := GetJSON(Export(efJSON, 'select *, 1 as i from a'));
  try
    AssertEquals(2, Data.Count);
    Row := TJSONObject(Data.Items[0]);
    AssertEquals(7, Row.Integers['i']);
    AssertEquals(1234567.89, Row.Floats['n'], 0.0001);
    AssertEquals('ação "x"; <b>&'#10'D''Ávila \', Row.Strings['s']);
    AssertEquals('2024-02-29T13:14:15.120', Row.Strings['d']);
    AssertEquals('2024-02-29', Row.Strings['dia']);
    AssertTrue(Row.Booleans['l']);
    AssertEquals('00FF10', Row.Strings['b']);
    AssertTrue(Row.Int64s['g'] = High(Int64));
    AssertEquals('nome repetido', 1, Row.Integers['i_1']);
    AssertTrue(TJSONObject(Data.Items[1]).Nulls['n']);
    AssertEquals('', TJSONObject(Data.Items[1]).Strings['s']);
  finally
    Data.Free;
  end;
end;

procedure TProductivityTest.ExportaXMLEHTML;
var
  Doc: TXMLDocument;
  Row: TDOMNode;
  Content: String;
begin
  Export(efXML, 'select *, char(1) as "a <b>" from a');
  ReadXMLFile(Doc, FDir + 'saida');
  try
    AssertEquals(2, Doc.DocumentElement.ChildNodes.Count);
    Row := Doc.DocumentElement.FirstChild;
    AssertEquals('ação "x"; <b>&'#10'D''Ávila \', Row.ChildNodes[3].TextContent);
    AssertEquals('a <b>', TDOMElement(Row.ChildNodes[9]).GetAttribute('nome'));
    AssertEquals('true', TDOMElement(Row.NextSibling.ChildNodes[0]).GetAttribute('nulo'));
    AssertEquals('', TDOMElement(Row.NextSibling.ChildNodes[3]).GetAttribute('nulo'));
  finally
    Doc.Free;
  end;
  Content := Export(efHTML, 'select * from a');
  Contains('<td>ação &quot;x&quot;; &lt;b&gt;&amp;'#10'D''Ávila \</td>', Content);
  Contains('<td class="nulo">NULL</td>', Content);
end;

procedure TProductivityTest.ExportaXLSX;
var
  Zip: TUnZipper;
  Sheet: String;
begin
  Export(efXLSX, 'select *, ''1899-01-01'' as velha from a');
  Zip := TUnZipper.Create;
  try
    Zip.FileName := FDir + 'saida';
    Zip.OutputPath := FDir + 'pacote';
    Zip.UnZipAllFiles;
  finally
    Zip.Free;
  end;
  {$IFDEF DARWIN}
  { No macOS, o TUnZipper extrai os arquivos sem permissão de leitura. }
  FpChmod(FDir + 'pacote/xl/worksheets/sheet1.xml', &644);
  {$ENDIF}
  Sheet := ReadFile(FDir + 'pacote' + PathDelim + 'xl' + PathDelim + 'worksheets' + PathDelim + 'sheet1.xml');
  Contains('<c r="A2"><v>7</v></c>', Sheet);
  Contains('<c r="B2"><v>1234567.89</v></c>', Sheet);
  Contains('<c r="E2" s="2"><v>45351.5515', Sheet);
  Contains('<c r="F2" s="1"><v>45351</v></c>', Sheet);
  Contains('<c r="G2" t="b"><v>1</v></c>', Sheet);
  Contains('9223372036854775807</t>', Sheet);
  Contains('<row r="3"><c r="D3"', Sheet);
  DeleteFile(FDir + 'pacote/xl/worksheets/sheet1.xml');
  DeleteFile(FDir + 'pacote/xl/_rels/workbook.xml.rels');
  DeleteFile(FDir + 'pacote/xl/workbook.xml');
  DeleteFile(FDir + 'pacote/xl/styles.xml');
  DeleteFile(FDir + 'pacote/_rels/.rels');
  DeleteFile(FDir + 'pacote/[Content_Types].xml');
  RemoveDir(FDir + 'pacote/xl/worksheets');
  RemoveDir(FDir + 'pacote/xl/_rels');
  RemoveDir(FDir + 'pacote/xl');
  RemoveDir(FDir + 'pacote/_rels');
  RemoveDir(FDir + 'pacote');
end;

procedure TProductivityTest.ExportaInsertQueRecriaOsDados;
var
  Results: TObjectList;
  Script: String;
begin
  Script := Export(efSQL, 'select * from a');
  RunStatement(FSession, StringReplace(SAMPLE, 'table a', 'table copia', [])).Free;
  Results := TObjectList.Create(True);
  try
    RunStatements(FSession, SplitSQL(Script, dbSQLite3), 0, nil, Results);
    AssertEquals(2, Results.Count);
    AssertEquals('', TExecResult(Results.Last).ErrorMessage);
  finally
    Results.Free;
  end;
  AssertEquals(Script, Export(efSQL, 'select * from copia'));
  Script := Export(efCSV, 'select count(*) from (select * from a except select * from copia)');
  Contains(#13#10'0'#13#10, Script);
  AssertEquals('quebras de linha em textos não mudam', 'x'#13#10'610A620D0A630D64'#13#10,
    Copy(Export(efCSV, 'select hex(''a'#10'b'#13#10'c'#13'd'')'#10'as x'), 4, MaxInt));
end;

function TProductivityTest.StopAtThird: Boolean;
begin
  Inc(FSteps);
  Result := FSteps > 2;
end;

procedure TProductivityTest.ExportacaoCanceladaNaoTocaNoArquivo;
var
  Kind: TExportFormat;
  Options: TExportOptions;
  Exporter: TFileExporter;
  Raised: Boolean;
begin
  with TFileStream.Create(FDir + 'saida', fmCreate) do
  try
    WriteByte(65);
  finally
    Free;
  end;
  Options := DefaultExportOptions;
  for Kind := Low(TExportFormat) to High(TExportFormat) do
  begin
    Options.Format := Kind;
    FSteps := 0;
    Raised := False;
    Exporter := CreateExporter(FDir + 'saida', Options);
    try
      try
        RunStatement(FSession, 'select * from a union all select * from a', 0, @StopAtThird, Exporter).Free;
      except
        on E: EExecutionCanceled do Raised := True;
      end;
    finally
      Exporter.Free;
    end;
    AssertTrue(Raised);
    AssertEquals('o arquivo anterior continua como estava', 'A', ReadFile(FDir + 'saida'));
  end;
  { TearDown confere que nada temporário sobrou. }
end;

procedure TProductivityTest.ReconheceATabela;
begin
  AssertEquals('a', GuessTableName('select * from a where x in (select y from b)', dbSQLite3));
  AssertEquals('s."T b"', GuessTableName('select x from s."T b" t order by 1, 2', dbPostgres));
  AssertEquals('', GuessTableName('select * from a, b', dbSQLite3));
  AssertEquals('', GuessTableName('select * from a t join b on 1 = 1', dbSQLite3));
  AssertEquals('', GuessTableName('select * from f(1)', dbPostgres));
  AssertEquals('', GuessTableName('select 1', dbSQLite3));
end;

initialization
  RegisterTest(TProductivityTest);

end.
