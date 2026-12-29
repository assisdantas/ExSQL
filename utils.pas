unit utils;

{$mode ObjFPC}{$H+}

interface

uses
  SysUtils, Dialogs, StdCtrls;

{ Localiza, migra e abre o banco interno. Propaga exceção em caso de falha. }
procedure CreateMainConnection;
procedure LoadDatabaseTypes(aList: TComboBox);

type
  { Application.OnException exige "procedure(...) of object"; um procedure
    solto não é compatível, daí este objeto-wrapper só para expor o método. }
  TAppExceptionHandler = class
    procedure Handle(Sender: TObject; E: Exception);
  end;

var
  AppExceptionHandler: TAppExceptionHandler;

implementation

uses
  SQLDB, upaths, ulog, uinternaldb;

procedure CreateMainConnection;
begin
  LoadSQLiteLibrary(SQLiteLibraryFile);
  PrepareInternalDatabase(InternalDatabaseFile, LegacyDatabaseFile);
  OpenInternalDatabase(InternalDatabaseFile);
end;

procedure LoadDatabaseTypes(aList: TComboBox);
var
  Query: TSQLQuery;
begin
  Query := TSQLQuery.Create(nil);
  Query.DataBase := MainConn;
  Query.Transaction := MainTrans;

  try
    with Query do
    begin
      Close;
      SQL.Clear;
      SQL.Text := 'SELECT CODTYPE, NAME FROM TYPE';

      try
        Open;

        aList.Items.Clear;
        if (not IsEmpty) then
        begin
          while (not EOF) do
          begin
            aList.Items.AddObject(
              FieldByName('NAME').AsString,
              TObject(PtrInt(FieldByName('CODTYPE').AsInteger))
            );
            Next;
          end;
        end;
      except
        on E: Exception do
        begin
          MessageDlg('Obter dados',
            'Ocorreu um erro ao obter dados do aplicativo. "'+E.Message+'"',
            mtError, [mbOk], 0, mbOk);
        end;
      end;
    end;
  finally
    FreeAndNil(Query);
  end;
end;

procedure TAppExceptionHandler.Handle(Sender: TObject; E: Exception);
begin
  { Registra em arquivo antes de exibir ao usuário, para permitir diagnóstico
    pós-morte de erros que o usuário não saiba/consiga descrever. }
  LogError('Exceção não tratada: ' + E.ClassName + ': ' + E.Message);

  MessageDlg('ExSQL',
    'Ocorreu um erro inesperado: "' + E.Message + '".' + LineEnding +
    'Detalhes foram registrados em "' + LogFile + '".',
    mtError, [mbOk], 0, mbOk);
end;

initialization
  AppExceptionHandler := TAppExceptionHandler.Create;

finalization
  AppExceptionHandler.Free;

end.
