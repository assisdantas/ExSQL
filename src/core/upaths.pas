unit upaths;

{$mode ObjFPC}{$H+}

interface

const
  { Permite apontar os dados para outra pasta (uso portátil e testes). }
  DATA_DIR_VARIABLE = 'EXSQL_DATA_DIR';

{ Pasta do executável, com separador no final. }
function AppDir: String;
{ Pasta de dados do usuário, com separador no final. É criada se não existir. }
function DataDir: String;
function InternalDatabaseFile: String;
function LayoutFile: String;
function SettingsFile: String;
function RecoveryDir: String;
function LogFile: String;
{ Locais usados até a versão 1.1, dentro da pasta do executável. }
function LegacyDatabaseFile: String;
function LegacyLayoutFile: String;
function SQLiteLibraryFile: String;

implementation

uses
  SysUtils;

function AppDir: String;
begin
  Result := ExtractFilePath(ExpandFileName(ParamStr(0)));
end;

function DataDir: String;
begin
  Result := GetEnvironmentVariable(DATA_DIR_VARIABLE);
  if Result = '' then
  begin
    {$IFDEF WINDOWS}
    Result := GetEnvironmentVariable('LOCALAPPDATA');
    if Result <> '' then
      Result := IncludeTrailingPathDelimiter(Result) + 'ExSQL';
    {$ELSE}
    Result := GetEnvironmentVariable('XDG_DATA_HOME');
    if Result = '' then
      Result := IncludeTrailingPathDelimiter(GetUserDir) + '.local/share';
    Result := IncludeTrailingPathDelimiter(Result) + 'exsql';
    {$ENDIF}
  end;
  if Result = '' then
    raise Exception.Create('Não foi possível localizar a pasta de dados do usuário.');

  Result := IncludeTrailingPathDelimiter(ExpandFileName(Result));
  if not ForceDirectories(Result) then
    raise Exception.Create('Não foi possível criar a pasta de dados "' + Result + '".');
end;

function InternalDatabaseFile: String;
begin
  Result := DataDir + 'connections.db';
end;

function LayoutFile: String;
begin
  Result := DataDir + 'layout.ini';
end;

function SettingsFile: String;
begin
  Result := DataDir + 'settings.ini';
end;

function RecoveryDir: String;
begin
  Result := DataDir + 'recovery' + PathDelim;
end;

function LogFile: String;
begin
  Result := DataDir + 'logs' + PathDelim + 'error.log';
end;

function LegacyDatabaseFile: String;
begin
  Result := AppDir + 'data' + PathDelim + 'connections.db';
end;

function LegacyLayoutFile: String;
begin
  Result := AppDir + 'data' + PathDelim + 'layout.ini';
end;

function SQLiteLibraryFile: String;
begin
  {$IFDEF WINDOWS}
  Result := AppDir + 'sqlite' + PathDelim + {$IFDEF CPU64}'x64'{$ELSE}'x86'{$ENDIF} + PathDelim + 'sqlite3.dll';
  {$ELSE}
  Result := {$IFDEF DARWIN}'/usr/lib/libsqlite3.dylib'{$ELSE}'libsqlite3.so.0'{$ENDIF};
  {$ENDIF}
end;

end.
