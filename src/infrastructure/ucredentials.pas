unit ucredentials;

{$mode ObjFPC}{$H+}

{ Proteção de senhas pelo sistema operacional. No Windows usa a DPAPI: o texto
  protegido só pode ser lido pelo mesmo usuário, no mesmo computador. Nos demais,
  cifra com AES-256 e uma chave aleatória guardada no chaveiro do usuário. }

interface

uses
  SysUtils;

type
  ECredentialError = class(Exception);

const
  PROTECTED_PREFIX = {$IFDEF WINDOWS}'dpapi:'{$ELSE}'keyring:'{$ENDIF};

function ProtectSecret(const aSecret: String): String;
function UnprotectSecret(const aProtected: String): String;
function IsProtectedSecret(const aValue: String): Boolean;

implementation

uses
  {$IFDEF WINDOWS}Windows,{$ELSE}Classes, SyncObjs, DCPrijndael, DCPsha256, ukeyring,{$ENDIF} base64;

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
const
  BLOCK = 16;
  DIGEST = 32;

type
  TDigest = array[0..DIGEST - 1] of Byte;

var
  Lock: TCriticalSection;
  CachedKey: String;

function RandomBytes(aCount: Integer): String;
var
  Source: TFileStream;
begin
  Result := '';
  SetLength(Result, aCount);
  Source := TFileStream.Create('/dev/urandom', fmOpenRead or fmShareDenyNone);
  try
    Source.ReadBuffer(Result[1], aCount);
  finally
    Source.Free;
  end;
end;

{ A chave do chaveiro. Só é criada ao proteger a primeira senha. }
function MasterKey(aCreate: Boolean): String;
begin
  Lock.Enter;
  try
    if CachedKey = '' then
    try
      CachedKey := ReadKeyringSecret;
      if (CachedKey = '') and aCreate then
      begin
        WriteKeyringSecret(EncodeStringBase64(RandomBytes(DIGEST)));
        { Lida de volta: outro ExSQL pode ter gravado ao mesmo tempo. }
        CachedKey := ReadKeyringSecret;
      end;
    except
      on E: EKeyring do
        raise ECredentialError.Create('Não foi possível usar o chaveiro do sistema, que protege as senhas. ' + E.Message);
    end;
    Result := CachedKey;
  finally
    Lock.Leave;
  end;
  if Result = '' then
    raise ECredentialError.Create('A chave que protege as senhas não está no chaveiro deste usuário. ' +
      'Edite a conexão e informe a senha novamente.');
end;

function HMAC(const aKey, aText: String): TDigest;
var
  Hash: TDCP_sha256;
  Pad: array[0..63] of Byte;
  i: Integer;
begin
  { As chaves usadas aqui sempre cabem no bloco de 64 bytes. }
  Result := Default(TDigest);
  Hash := TDCP_sha256.Create(nil);
  try
    for i := 0 to High(Pad) do
      if i < Length(aKey) then Pad[i] := Ord(aKey[i + 1]) xor $36 else Pad[i] := $36;
    Hash.Init;
    Hash.Update(Pad, SizeOf(Pad));
    if aText <> '' then Hash.Update(aText[1], Length(aText));
    Hash.Final(Result);
    for i := 0 to High(Pad) do Pad[i] := Pad[i] xor $36 xor $5C;
    Hash.Init;
    Hash.Update(Pad, SizeOf(Pad));
    Hash.Update(Result, SizeOf(Result));
    Hash.Final(Result);
  finally
    Hash.Free;
  end;
end;

function DigestText(const aDigest: TDigest): String;
begin
  Result := '';
  SetString(Result, PChar(@aDigest[0]), DIGEST);
end;

{ AES em modo CTR: a mesma operação cifra e decifra. }
function Transform(const aMaster, aVector, aText: String): String;
var
  Cipher: TDCP_rijndael;
  Key: TDigest;
begin
  Result := '';
  SetLength(Result, Length(aText));
  if aText = '' then Exit;
  Key := HMAC(aMaster, 'cifra');
  Cipher := TDCP_rijndael.Create(nil);
  try
    Cipher.Init(Key, DIGEST * 8, @aVector[1]);
    Cipher.EncryptCTR(aText[1], Result[1], Length(aText));
  finally
    Cipher.Burn;
    Cipher.Free;
  end;
end;

function Signature(const aMaster, aContent: String): String;
begin
  Result := DigestText(HMAC(DigestText(HMAC(aMaster, 'assinatura')), aContent));
end;

function ProtectSecret(const aSecret: String): String;
var
  Master, Content: String;
begin
  if aSecret = '' then Exit('');
  Master := MasterKey(True);
  Content := RandomBytes(BLOCK);
  Content := Content + Transform(Master, Content, aSecret);
  Result := PROTECTED_PREFIX + EncodeStringBase64(Content + Signature(Master, Content));
end;

function UnprotectSecret(const aProtected: String): String;
var
  Raw, Master, Content, Expected: String;
  Difference, i: Integer;
begin
  if aProtected = '' then Exit('');
  if not IsProtectedSecret(aProtected) then
    raise ECredentialError.Create('A senha salva está em um formato desconhecido. Edite a conexão e informe a senha novamente.');
  Raw := DecodeStringBase64(Copy(aProtected, Length(PROTECTED_PREFIX) + 1, MaxInt));
  Difference := 1;
  Content := '';
  Master := '';
  if Length(Raw) > BLOCK + DIGEST then
  begin
    Master := MasterKey(False);
    Content := Copy(Raw, 1, Length(Raw) - DIGEST);
    Expected := Signature(Master, Content);
    Difference := 0;
    for i := 1 to DIGEST do
      Difference := Difference or (Ord(Expected[i]) xor Ord(Raw[Length(Content) + i]));
  end;
  if Difference <> 0 then
    raise ECredentialError.Create('Não foi possível ler a senha salva. Ela só pode ser lida pelo usuário e ' +
      'computador que a gravaram. Edite a conexão e informe a senha novamente.');
  Result := Transform(Master, Copy(Content, 1, BLOCK), Copy(Content, BLOCK + 1, MaxInt));
end;

initialization
  Lock := TCriticalSection.Create;

finalization
  Lock.Free;
{$ENDIF}

end.
