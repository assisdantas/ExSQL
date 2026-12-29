unit ulegacycipher;

{$mode ObjFPC}{$H+}

{ Leitura das senhas gravadas até a versão 1.1. Usada somente na migração do
  banco interno; nenhuma senha nova é gravada neste formato. }

interface

const
  LEGACY_CIPHER_KEY = 'ExSQL-Connection-Password-Key-v1';

function DecryptLegacyPassword(const aPassword: String): String;

implementation

uses
  DCPrijndael, DCPsha256;

function DecryptLegacyPassword(const aPassword: String): String;
var
  Cipher: TDCP_rijndael;
begin
  if aPassword = '' then Exit('');

  Cipher := TDCP_rijndael.Create(nil);
  try
    Cipher.InitStr(LEGACY_CIPHER_KEY, TDCP_sha256);
    Result := Cipher.DecryptString(aPassword);
  finally
    Cipher.Burn;
    Cipher.Free;
  end;
end;

end.
