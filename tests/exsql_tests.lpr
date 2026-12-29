program exsql_tests;

{$mode objfpc}{$H+}

uses
  {$IFDEF UNIX}cthreads,{$ENDIF}
  Interfaces, Forms, Classes, SysUtils, fpcunit, testregistry,
  upaths, uinternaldb, test_sqltext, test_queryexec, test_editor, test_internaldb,
  test_blockselector, test_mainform, test_servers;

procedure PrintFailures(aList: TFPList; const aKind: String);
var
  i: Integer;
begin
  for i := 0 to aList.Count - 1 do
    WriteLn(aKind, ': ', TTestFailure(aList[i]).AsString);
end;

var
  Results: TTestResult;
begin
  Application.Initialize;
  LoadSQLiteLibrary(SQLiteLibraryFile);
  Results := TTestResult.Create;
  try
    GetTestRegistry.Run(Results);
    PrintFailures(Results.Failures, 'FALHA');
    PrintFailures(Results.Errors, 'ERRO');
    WriteLn(Format('%d testes, %d falhas, %d erros',
      [Results.RunTests, Results.NumberOfFailures, Results.NumberOfErrors]));
    if (Results.RunTests = 0) or not Results.WasSuccessful then
      ExitCode := 1;
  finally
    Results.Free;
  end;
end.
