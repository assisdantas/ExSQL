unit test_sqltext;

{$mode objfpc}{$H+}

interface

uses
  fpcunit, testregistry;

type
  TSQLTextTest = class(TTestCase)
  private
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
    procedure SeparaUltimaInstrucao;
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

procedure TSQLTextTest.SeparaUltimaInstrucao;
begin
  AssertEquals('select '';'' x', GetLastStatement('insert into a values (1); select '';'' x; -- fim;'));
  AssertEquals('', GetLastStatement(' ; '));
end;

initialization
  RegisterTest(TSQLTextTest);

end.
