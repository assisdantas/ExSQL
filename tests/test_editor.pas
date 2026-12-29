unit test_editor;

{$mode objfpc}{$H+}

{ Formatação, comentários, autocompletar, arquivos e recuperação. }

interface

uses
  Classes, fpcunit, testregistry;

type
  TEditorTest = class(TTestCase)
  private
    FDir: String;
    procedure CheckFile(const aBytes, aExpected: String);
  protected
    procedure SetUp; override;
    procedure TearDown; override;
  published
    procedure FormataConsulta;
    procedure FormatarPreservaConteudo;
    procedure FormatarNaoTocaEmRotinas;
    procedure ComentaEDescomenta;
    procedure CompletaSemConexao;
    procedure PreservaCodificacao;
    procedure TrocaParaUTF8QuandoNaoCabe;
    procedure RecuperaSoExecucoesInterrompidas;
    procedure PreferenciasPadrao;
  end;

implementation

uses
  SysUtils, Contnrs, udbtypes, usqlformat, ucompletion, utextfile, urecovery, usettings;

procedure TEditorTest.SetUp;
begin
  FDir := GetTempFileName('', 'exsqled');
  DeleteFile(FDir);
  ForceDirectories(FDir);
  FDir := IncludeTrailingPathDelimiter(FDir);
end;

procedure TEditorTest.TearDown;
begin
  DeleteFile(FDir + 'a.sql');
  AssertTrue('restou arquivo temporário em ' + FDir, RemoveDir(ExcludeTrailingPathDelimiter(FDir)));
end;

procedure WriteBytes(const aFileName, aBytes: String);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(aFileName, fmCreate);
  try
    if aBytes <> '' then Stream.WriteBuffer(aBytes[1], Length(aBytes));
  finally
    Stream.Free;
  end;
end;

function ReadBytes(const aFileName: String): String;
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(aFileName, fmOpenRead);
  try
    Result := '';
    SetLength(Result, Stream.Size);
    if Result <> '' then Stream.ReadBuffer(Result[1], Stream.Size);
  finally
    Stream.Free;
  end;
end;

function Lines(const aItems: array of String): String;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to High(aItems) do
  begin
    if i > 0 then Result := Result + LineEnding;
    Result := Result + aItems[i];
  end;
end;

procedure TEditorTest.FormataConsulta;
begin
  AssertEquals(Lines(['SELECT a.x,', '  COUNT(*) AS n', 'FROM a', 'LEFT JOIN b ON b.id = a.id', 'WHERE a.x > 1',
    '  AND a.y BETWEEN 1 AND 2', 'GROUP BY a.x', 'ORDER BY n DESC;']),
    FormatSQL('select a.x, count(*) as n from a left join b on b.id = a.id where a.x > 1 and a.y between 1 and 2 ' +
    'group by a.x order by n desc;', dbPostgres));
  AssertEquals(Lines(['SELECT *', 'FROM (', '  SELECT 1', ') t']), FormatSQL('select * from (select 1) t', dbPostgres));
  AssertEquals(Lines(['UPDATE t', 'SET a = 1,', '  b = 2', 'WHERE id = 3']),
    FormatSQL('update t set a = 1, b = 2 where id = 3', dbPostgres));
end;

procedure TEditorTest.FormatarPreservaConteudo;
const
  SAMPLES: array[0..7] of String = (
    'select ''from  where'', "Coluna  X" from t -- fim'#10'where a = 1',
    'select /* nota */ a from t',
    'select left(a, 2), right(b, 1) from t',
    'select a from t where x in (select y from z where z.k = t.k) for update',
    'insert into t (a, b) values (1, '';''), (2, ''x'')',
    'with c as (select 1 as n) select n from c union all select 2',
    'delete from t where a is null',
    'select -1, a - -1, b::text, c->>''k'' from t where d <> 2 and e >= 3');
var
  i: Integer;
  Once: String;
begin
  for i := 0 to High(SAMPLES) do
  begin
    Once := FormatSQL(SAMPLES[i], dbPostgres);
    AssertTrue('deveria formatar: ' + SAMPLES[i], Once <> SAMPLES[i]);
    AssertEquals('formatar de novo não muda nada', Once, FormatSQL(Once, dbPostgres));
  end;
  AssertTrue('comentário continua sozinho na linha',
    Pos('-- fim' + LineEnding, FormatSQL(SAMPLES[0], dbPostgres)) > 0);
  AssertTrue('texto intacto', Pos('''from  where''', FormatSQL(SAMPLES[0], dbPostgres)) > 0);
  AssertEquals('texto incompleto fica como está', 'select ''abc', FormatSQL('select ''abc', dbPostgres));
end;

procedure TEditorTest.FormatarNaoTocaEmRotinas;
const
  SOURCE = 'create function f() returns int as $$ begin  return 1; end $$ language plpgsql;';
begin
  AssertEquals(SOURCE, FormatSQL(SOURCE, dbPostgres));
end;

procedure TEditorTest.ComentaEDescomenta;
begin
  AssertEquals(Lines(['-- a', '', '--   b']), ToggleLineComment(Lines(['a', '', '  b'])));
  AssertEquals(Lines(['a', '', '  b']), ToggleLineComment(Lines(['-- a', '', '--   b'])));
  AssertEquals('mistura comenta tudo', Lines(['-- -- a', '-- b']), ToggleLineComment(Lines(['-- a', 'b'])));
  AssertEquals('a', ToggleLineComment('--a'));
  AssertEquals('', ToggleLineComment(''));
end;

procedure TEditorTest.CompletaSemConexao;
var
  Words, Found: TStringList;
begin
  Words := TStringList.Create;
  Found := TStringList.Create;
  try
    Words.CommaText := 'SELECT,SET,FROM';
    BuildCompletion('se', 1, 'se', dbSQLite3, nil, Words, Found);
    AssertEquals('SELECT,SET', Found.CommaText);
    BuildCompletion('select ''se''', 9, 'se', dbSQLite3, nil, Words, Found);
    AssertEquals('nada dentro de um texto', 0, Found.Count);
    BuildCompletion('', 1, '', dbSQLite3, nil, Words, Found);
    AssertEquals(3, Found.Count);
  finally
    Found.Free;
    Words.Free;
  end;
end;

procedure TEditorTest.CheckFile(const aBytes, aExpected: String);
var
  Kind: TTextFormat;
  Content: String;
begin
  WriteBytes(FDir + 'a.sql', aBytes);
  Content := LoadTextFile(FDir + 'a.sql', Kind);
  AssertEquals(aExpected, Content);
  SaveTextFile(FDir + 'a.sql', Content, Kind);
  AssertTrue('os bytes devem ser os mesmos', ReadBytes(FDir + 'a.sql') = aBytes);
end;

procedure TEditorTest.PreservaCodificacao;
begin
  CheckFile('ação'#10'b', 'ação'#10'b');
  CheckFile('ação'#13#10'b'#13#10, 'ação'#13#10'b'#13#10);
  CheckFile(#$EF#$BB#$BF'ação', 'ação');
  CheckFile(#$FF#$FE'a'#0#$E7#0, 'aç');
  CheckFile(#$FE#$FF#0'a'#0#$E7, 'aç');
  CheckFile('a'#$E7#$E3'o', 'ação');
  CheckFile('', '');
end;

procedure TEditorTest.TrocaParaUTF8QuandoNaoCabe;
var
  Kind: TTextFormat;
begin
  WriteBytes(FDir + 'a.sql', 'a'#$E7#$E3'o');
  LoadTextFile(FDir + 'a.sql', Kind);
  SaveTextFile(FDir + 'a.sql', 'ação 日本', Kind);
  AssertEquals('', Kind.Encoding);
  AssertEquals('ação 日本', LoadTextFile(FDir + 'a.sql', Kind));
end;

procedure TEditorTest.RecuperaSoExecucoesInterrompidas;
var
  Store, Other: TRecoveryStore;
  Items: TObjectList;
  Lost: String;
begin
  Store := TRecoveryStore.Create(FDir);
  Other := TRecoveryStore.Create(FDir);
  try
    Store.Store(Store.NewId, 7, 'C:\ação.sql', 'select 1');
    Items := Other.LoadOrphans;
    AssertEquals('execução em andamento é ignorada', 0, Items.Count);
    Items.Free;

    Lost := FDir + 'perdida' + PathDelim;
    ForceDirectories(Lost);
    WriteBytes(Lost + 'lock', '');
    WriteBytes(Lost + '1.sql', 'select ''é''');
    WriteBytes(Lost + '1.ini', '[Document]'#13#10'Connection=9'#13#10'FileName=C:\x.sql');
    Items := Other.LoadOrphans;
    try
      AssertEquals(1, Items.Count);
      AssertEquals('select ''é''', TRecoveredDocument(Items[0]).Text);
      AssertEquals(9, TRecoveredDocument(Items[0]).CodConn);
      AssertEquals('C:\x.sql', TRecoveredDocument(Items[0]).FileName);
    finally
      Items.Free;
    end;
    Other.DiscardOrphans;
    AssertFalse(DirectoryExists(Lost));
  finally
    Other.Free;
    Store.Free;
  end;
end;

procedure TEditorTest.PreferenciasPadrao;
var
  Settings: TSettings;
begin
  Settings := TSettings.Create;
  try
    Settings.Load(FDir + 'a.sql');
    AssertEquals(DEFAULT_MAX_ROWS, Settings.MaxRows);
    AssertFalse(Settings.AutoCommit);
    AssertEquals('F5', Settings.GetShortCut('x', 'F5'));
    Settings.SetShortCut('x', '');
    Settings.MaxRows := 0;
    Settings.Save(FDir + 'a.sql');
    Settings.Load(FDir + 'a.sql');
    AssertEquals('sem limite', 0, Settings.MaxRows);
    AssertEquals('atalho removido continua removido', '', Settings.GetShortCut('x', 'F5'));
  finally
    Settings.Free;
  end;
end;

initialization
  RegisterTest(TEditorTest);

end.
