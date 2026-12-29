unit test_sqltext;

{$mode objfpc}{$H+}

interface

uses
  fpcunit, testregistry, udbtypes;

type
  TSQLTextTest = class(TTestCase)
  private
    procedure CheckSplit(const aText: String; aType: TDBType; const aExpected: array of String);
    procedure CheckSorted(const aExpected, aSQL: String);
  published
    procedure OrdenaConsultaSimples;
    procedure PreservaSubconsulta;
    procedure PreservaClausulasFinais;
    procedure IgnoraTextoEComentario;
    procedure LeDirecaoAtual;
    procedure ReconheceLeituraPura;
    procedure SuspeitaDeEscrita;
    procedure ReconheceComandosDeTransacao;
    procedure DivideInstrucoes;
    procedure DivideRotinasPorBanco;
    procedure LocalizaInstrucaoNoCursor;
    procedure ClassificaComandos;
  end;

implementation

uses
  SysUtils, usqltext;

procedure TSQLTextTest.CheckSorted(const aExpected, aSQL: String);
begin
  AssertEquals(aExpected, StringReplace(BuildSortedSQL(aSQL, 2, 'DESC'), LineEnding, ' ', [rfReplaceAll]));
end;

procedure TSQLTextTest.OrdenaConsultaSimples;
begin
  CheckSorted('select a, b from t ORDER BY 2 DESC', 'select a, b from t');
  CheckSorted('select a, b from t ORDER BY 2 DESC', 'select a, b from t order by a, b desc;');
end;

procedure TSQLTextTest.PreservaSubconsulta;
begin
  CheckSorted('select * from (select x from a order by x limit 5) s where x>1 ORDER BY 2 DESC',
    'select * from (select x from a order by x limit 5) s where x>1');
  CheckSorted('select a, row_number() over (order by a) from t ORDER BY 2 DESC',
    'select a, row_number() over (order by a) from t');
end;

procedure TSQLTextTest.PreservaClausulasFinais;
begin
  CheckSorted('select * from a ORDER BY 2 DESC limit 5', 'select * from a order by x limit 5');
  CheckSorted('select * from a ORDER BY 2 DESC limit 5', 'select * from a limit 5');
  CheckSorted('select * from a ORDER BY 2 DESC offset 5 rows fetch next 5 rows only',
    'select * from a order by x offset 5 rows fetch next 5 rows only');
end;

procedure TSQLTextTest.IgnoraTextoEComentario;
begin
  CheckSorted('select ''order by x'' from a ORDER BY 2 DESC', 'select ''order by x'' from a');
  CheckSorted('select 1 from a ORDER BY 2 DESC', 'select 1 from a -- order by x');
  CheckSorted('select "limit" from a ORDER BY 2 DESC', 'select "limit" from a');
end;

procedure TSQLTextTest.LeDirecaoAtual;
begin
  AssertEquals('DESC', GetSortDirection(BuildSortedSQL('select * from a limit 3', 1, 'DESC'), 1, 'x'));
  AssertEquals('ASC', GetSortDirection('select * from a order by nome', 1, 'NOME'));
  AssertEquals('', GetSortDirection('select * from a order by nome, idade', 1, 'nome'));
  AssertEquals('', GetSortDirection('select * from a order by outro', 1, 'nome'));
  AssertEquals('', GetSortDirection('select * from a', 1, 'nome'));
end;

procedure TSQLTextTest.ReconheceLeituraPura;
begin
  AssertTrue(IsPlainRead('select * from a'));
  AssertTrue(IsPlainRead('-- update'#10'select count(*), max(x) from a where x in (1, 2);'));
  AssertTrue(IsPlainRead('with q as (select 1 n) select * from q'));
  AssertTrue(IsPlainRead('select ''delete'' from a'));
end;

procedure TSQLTextTest.SuspeitaDeEscrita;
begin
  AssertFalse(IsPlainRead('insert into a values (1)'));
  AssertFalse(IsPlainRead('with q as (select 1 n) insert into a select n from q'));
  AssertFalse(IsPlainRead('select * into b from a'));
  AssertFalse(IsPlainRead('select * from a for update'));
  AssertFalse(IsPlainRead('select grava_log(1)'));
  AssertFalse(IsPlainRead('select dbo.count(1)'));
  AssertFalse(IsPlainRead('select 1; delete from a'));
  AssertFalse(IsPlainRead('select ''abc'));
  AssertFalse(IsPlainRead('pragma user_version = 3'));
  AssertFalse(IsPlainRead(''));
end;

procedure TSQLTextTest.ReconheceComandosDeTransacao;
begin
  AssertTrue(IsCommitCommand(' commit; '));
  AssertTrue(IsRollbackCommand('ROLLBACK WORK'));
  AssertFalse(IsRollbackCommand('rollback to savepoint s1'));
  AssertFalse(IsCommitCommand('select 1'));
end;

procedure TSQLTextTest.CheckSplit(const aText: String; aType: TDBType; const aExpected: array of String);
var
  Items: TSQLStatements;
  i: Integer;
begin
  Items := SplitSQL(aText, aType);
  AssertEquals('quantidade em: ' + aText, Length(aExpected), Length(Items));
  for i := 0 to High(Items) do
  begin
    AssertEquals(aExpected[i], Items[i].Text);
    AssertEquals('posição', Items[i].Text, Copy(aText, Items[i].Start, Items[i].Stop - Items[i].Start + 1));
  end;
end;

procedure TSQLTextTest.DivideInstrucoes;
begin
  CheckSplit('select '';'' x; -- fim;'#10' select 2 ;; ', dbSQLite3, ['select '';'' x', 'select 2']);
  CheckSplit(' ; -- nada'#10, dbUnknown, []);
  CheckSplit('select ''a\'';b'', 1; select 2 # x;y'#10'; select 3', dbMySQL, ['select ''a\'';b'', 1', 'select 2', 'select 3']);
  CheckSplit('select 5--2'#10'; select 2', dbMySQL, ['select 5--2', 'select 2']);
  CheckSplit('select a[1]; select '']''', dbPostgres, ['select a[1]', 'select '']''']);
  CheckSplit('/* a /* b; */ c; */ select 1; select E''\'';''', dbPostgres, ['select 1', 'select E''\'';''']);
  CheckSplit('select q''[it''s; ok]'' from dual; select 2 from dual', dbOracle,
    ['select q''[it''s; ok]'' from dual', 'select 2 from dual']);
  AssertEquals(3, SplitSQL('select 1;'#13#10#13#10'select 2;', dbUnknown)[1].Line);
end;

procedure TSQLTextTest.DivideRotinasPorBanco;
const
  TRIGGER = 'create trigger t after insert on a begin update a set x = case when 1 then 2 end; delete from b; end';
  PGFUNC = 'create function f() returns int as $f$ begin return 1; end; $f$ language plpgsql';
  FBPROC = 'create procedure p returns (x int) as declare variable y int; begin x = 1; if (x = 1) then begin suspend; end end';
  MYPROC = 'create procedure p() begin if 1 then select 1; end if; while 0 do select 2; end while; end';
  ORBLOCK = 'declare n number; begin n := 1; end;';
  MSBATCH = 'declare @x int; set @x = 1; select @x;';
begin
  CheckSplit(TRIGGER + '; select 1;', dbSQLite3, [TRIGGER, 'select 1']);
  CheckSplit(PGFUNC + '; begin; select 1; commit;', dbPostgres, [PGFUNC, 'begin', 'select 1', 'commit']);
  CheckSplit(FBPROC + '; select 1 from t', dbFirebird, [FBPROC, 'select 1 from t']);
  CheckSplit('set term ^ ;'#10 + FBPROC + '^'#10'set term ; ^'#10'select 1 from t; select 2 from t;', dbFirebird,
    [FBPROC, 'select 1 from t', 'select 2 from t']);
  CheckSplit('alter trigger t inactive; select 1 from t;', dbFirebird, ['alter trigger t inactive', 'select 1 from t']);
  CheckSplit(MYPROC + '; select 3', dbMySQL, [MYPROC, 'select 3']);
  CheckSplit('DELIMITER $$'#10 + MYPROC + '$$'#10'DELIMITER ;'#10'select 3; select 4', dbMySQL,
    [MYPROC, 'select 3', 'select 4']);
  CheckSplit(ORBLOCK + #10'/'#10'select 1 from dual;'#10, dbOracle, [ORBLOCK, 'select 1 from dual']);
  CheckSplit(MSBATCH + #10'GO'#10'select 1; select 2'#10'go'#10, dbMSSQL, [MSBATCH, 'select 1', 'select 2']);
end;

procedure TSQLTextTest.LocalizaInstrucaoNoCursor;
var
  Items: TSQLStatements;
begin
  Items := SplitSQL('select 1;'#10'select 2;'#10, dbUnknown);
  AssertEquals(0, StatementAt(Items, 1));
  AssertEquals('logo após o terminador', 0, StatementAt(Items, 10));
  AssertEquals(1, StatementAt(Items, 11));
  AssertEquals('depois da última', 1, StatementAt(Items, 99));
  AssertEquals(-1, StatementAt(nil, 1));
end;

procedure TSQLTextTest.ClassificaComandos;
begin
  AssertTrue(IsRepeatable('select minha_funcao(x) from a'));
  AssertFalse(IsRepeatable('with q as (insert into a values (1) returning x) select * from q', dbPostgres));
  AssertTrue(IsBeginCommand('begin', dbPostgres));
  AssertTrue(IsBeginCommand('start transaction', dbMySQL));
  AssertFalse(IsBeginCommand('begin null; end;', dbOracle));
  AssertTrue(CommitsImplicitly('create table a (x int)', dbMySQL));
  AssertFalse(CommitsImplicitly('create temporary table a (x int)', dbMySQL));
  AssertFalse(CommitsImplicitly('create table a (x int)', dbPostgres));
  AssertTrue(ForbidsTransaction('create index concurrently i on a (x)', dbPostgres));
  AssertTrue(ForbidsTransaction('pragma journal_mode = wal', dbSQLite3));
  AssertFalse(ForbidsTransaction('pragma journal_mode', dbSQLite3));
  AssertTrue(ReturnsRows('insert into a values (1) returning x', dbPostgres));
  AssertFalse(ReturnsRows('insert into a values (''returning'')', dbPostgres));
end;

initialization
  RegisterTest(TSQLTextTest);

end.
