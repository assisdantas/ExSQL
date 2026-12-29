unit ucredentials;

{$mode ObjFPC}{$H+}

{ Proteção de senhas pelo sistema operacional. No Windows usa a DPAPI: o texto
  protegido só pode ser lido pelo mesmo usuário, no mesmo computador. }

interface

uses
  SysUtils;

type
  ECredentialError = class(Exception);

const
  PROTECTED_PREFIX = 'dpapi:';

function ProtectSecret(const aSecret: String): String;
function UnprotectSecret(const aProtected: String): String;
function IsProtectedSecret(const aValue: String): Boolean;

implementation

uses
  {$IFDEF WINDOWS}Windows,{$ENDIF} base64;

function IsProtectedSecret(const aValue: String): Boolean;
begin
  Result := Copy(aValue, 1, Length(PROTECTED_PREFIX)) = PROTECTED_PREFIX;
end;

{$IFDEF WINDOWS}
const
  CRYPTPROTECT_UI_FORBIDDEN = 1;

type
  TDataBlob = record
    Size: DWORD;
    Data: PByte;
  end;
  PDataBlob = ^TDataBlob;

function CryptProtectData(DataIn: PDataBlob; Description: PWideChar; Entropy: PDataBlob;
  Reserved, Prompt: Pointer; Flags: DWORD; DataOut: PDataBlob): BOOL; stdcall; external 'crypt32.dll';
function CryptUnprotectData(DataIn: PDataBlob; Description: PPWideChar; Entropy: PDataBlob;
  Reserved, Prompt: Pointer; Flags: DWORD; DataOut: PDataBlob): BOOL; stdcall; external 'crypt32.dll';

{ Copia o bloco devolvido pela DPAPI, apaga o original da memória e o libera. }
function TakeBlob(var aBlob: TDataBlob): String;
begin
  Result := '';
  SetString(Result, PChar(aBlob.Data), aBlob.Size);
  if Assigned(aBlob.Data) then
  begin
    FillChar(aBlob.Data^, aBlob.Size, 0);
    LocalFree(HLOCAL(aBlob.Data));
  end;
end;

function ProtectSecret(const aSecret: String): String;
var
  Source, Target: TDataBlob;
begin
  if aSecret = '' then Exit('');

  Source.Size := Length(aSecret);
  Source.Data := PByte(PChar(aSecret));
  Target.Size := 0;
  Target.Data := nil;
  if not CryptProtectData(@Source, nil, nil, nil, nil, CRYPTPROTECT_UI_FORBIDDEN, @Target) then
    raise ECredentialError.Create('Não foi possível proteger a senha: ' + SysErrorMessage(GetLastError));
  Result := PROTECTED_PREFIX + EncodeStringBase64(TakeBlob(Target));
end;

function UnprotectSecret(const aProtected: String): String;
var
  Source, Target: TDataBlob;
  Raw: String;
begin
  if aProtected = '' then Exit('');
  if not IsProtectedSecret(aProtected) then
    raise ECredentialError.Create('A senha salva está em um formato desconhecido. Edite a conexão e informe a senha novamente.');

  Raw := DecodeStringBase64(Copy(aProtected, Length(PROTECTED_PREFIX) + 1, MaxInt));
  Source.Size := Length(Raw);
  Source.Data := PByte(PChar(Raw));
  Target.Size := 0;
  Target.Data := nil;
  if not CryptUnprotectData(@Source, nil, nil, nil, nil, CRYPTPROTECT_UI_FORBIDDEN, @Target) then
    raise ECredentialError.Create('Não foi possível ler a senha salva. Ela só pode ser lida pelo usuário e ' +
      'computador que a gravaram. Edite a conexão e informe a senha novamente.');
  Result := TakeBlob(Target);
end;
{$ELSE}
function ProtectSecret(const aSecret: String): String;
begin
  if aSecret = '' then Exit('');
  raise ECredentialError.Create('Salvar senhas ainda não é suportado neste sistema operacional.');
end;

function UnprotectSecret(const aProtected: String): String;
begin
  if aProtected = '' then Exit('');
  raise ECredentialError.Create('Ler senhas salvas ainda não é suportado neste sistema operacional.');
end;
{$ENDIF}

end.
