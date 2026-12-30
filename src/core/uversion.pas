unit uversion;

{$mode ObjFPC}{$H+}

interface

{ Versão gravada no executável, como "1.2.0". Vazia se não houver. }
function AppVersion: String;

implementation

uses
  Classes, SysUtils, resource, versiontypes, versionresource;

function AppVersion: String;
var
  Stream: TResourceStream;
  Resource: TVersionResource;
begin
  Result := '';
  if FindResource(HINSTANCE, PChar(1), PChar(RT_VERSION)) = 0 then Exit;
  Stream := TResourceStream.CreateFromID(HINSTANCE, 1, PChar(RT_VERSION));
  try
    Resource := TVersionResource.Create;
    try
      Resource.SetCustomRawDataStream(Stream);
      { O acesso às informações é que lê o recurso. }
      with Resource.FixedInfo do
        Result := Format('%d.%d.%d', [FileVersion[0], FileVersion[1], FileVersion[2]]);
      Resource.SetCustomRawDataStream(nil);
    finally
      Resource.Free;
    end;
  finally
    Stream.Free;
  end;
end;

end.
