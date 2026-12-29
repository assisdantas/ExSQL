unit ulog;

{$mode ObjFPC}{$H+}

interface

function GetDateTime: String;
{ Nunca propaga exceção: falhar ao registrar não pode esconder o erro original. }
procedure LogError(const aMessage: String);

implementation

uses
  SysUtils, upaths;

function GetDateTime: String;
begin
  Result := FormatDateTime('dd-mm-yyyy hh:nn:ss', Now);
end;

procedure LogError(const aMessage: String);
var
  Output: TextFile;
  FileName: String;
begin
  try
    FileName := LogFile;
    ForceDirectories(ExtractFilePath(FileName));
    AssignFile(Output, FileName);
    if FileExists(FileName) then
      Append(Output)
    else
      Rewrite(Output);
    try
      WriteLn(Output, '[' + GetDateTime + '] ' + aMessage);
    finally
      CloseFile(Output);
    end;
  except
  end;
end;

end.
