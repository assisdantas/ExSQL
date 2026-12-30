unit ukeyring;

{$mode ObjFPC}{$H+}

{ Chaveiro do sistema: Secret Service no Linux e Keychain no macOS. O ExSQL guarda
  nele uma única chave, com a qual cifra as senhas das conexões. }

interface

uses
  SysUtils;

type
  EKeyring = class(Exception);

{$IFNDEF WINDOWS}
{ Vazio se a chave ainda não existe. }
function ReadKeyringSecret: String;
procedure WriteKeyringSecret(const aSecret: String);
{$ENDIF}

implementation

{$IFNDEF WINDOWS}

{$IFNDEF DARWIN}
uses
  dynlibs, ctypes;
{$ENDIF}

const
  SERVICE = 'ExSQL';
  ACCOUNT = 'connections';

{$IFDEF DARWIN}
{$linkframework Security}

function SecKeychainAddGenericPassword(aKeychain: Pointer; aServiceLength: UInt32; aService: PChar;
  aAccountLength: UInt32; aAccount: PChar; aLength: UInt32; aData: Pointer; aItem: Pointer): Int32; cdecl; external;
function SecKeychainFindGenericPassword(aKeychain: Pointer; aServiceLength: UInt32; aService: PChar;
  aAccountLength: UInt32; aAccount: PChar; out aLength: UInt32; out aData: Pointer; aItem: Pointer): Int32; cdecl; external;
function SecKeychainItemFreeContent(aAttributes, aData: Pointer): Int32; cdecl; external;

const
  errSecItemNotFound = -25300;

function ReadKeyringSecret: String;
var
  Status: Int32;
  Size: UInt32;
  Data: Pointer;
begin
  Result := '';
  Status := SecKeychainFindGenericPassword(nil, Length(SERVICE), SERVICE, Length(ACCOUNT), ACCOUNT, Size, Data, nil);
  if Status = errSecItemNotFound then Exit;
  if Status <> 0 then
    raise EKeyring.CreateFmt('O Keychain recusou a leitura (código %d).', [Status]);
  SetString(Result, PChar(Data), Size);
  SecKeychainItemFreeContent(nil, Data);
end;

procedure WriteKeyringSecret(const aSecret: String);
var
  Status: Int32;
begin
  Status := SecKeychainAddGenericPassword(nil, Length(SERVICE), SERVICE, Length(ACCOUNT), ACCOUNT,
    Length(aSecret), PChar(aSecret), nil);
  if Status <> 0 then
    raise EKeyring.CreateFmt('O Keychain recusou a gravação (código %d).', [Status]);
end;
{$ELSE}

type
  TSecretSchema = record
    Name: PChar;
    Flags: cint;
    Attributes: array[0..31] of record
      Name: PChar;
      Kind: cint;
    end;
    Reserved: cint;
    Reserved1: array[0..6] of Pointer;
  end;

  PGError = ^TGError;
  TGError = record
    Domain: cuint32;
    Code: cint;
    Message: PChar;
  end;

var
  Schema: TSecretSchema;
  Loaded: Boolean = False;
  g_hash_table_new: function(aHash, aEqual: Pointer): Pointer; cdecl;
  g_hash_table_insert: function(aTable, aKey, aValue: Pointer): cint; cdecl;
  g_hash_table_unref: procedure(aTable: Pointer); cdecl;
  g_error_free: procedure(aError: PGError); cdecl;
  g_str_hash, g_str_equal: Pointer;
  secret_password_storev_sync: function(aSchema, aAttributes: Pointer; aCollection, aLabel, aPassword: PChar;
    aCancellable: Pointer; var aError: PGError): cint; cdecl;
  secret_password_lookupv_sync: function(aSchema, aAttributes, aCancellable: Pointer; var aError: PGError): PChar; cdecl;
  secret_password_free: procedure(aPassword: PChar); cdecl;

procedure LoadLibraries;
var
  GLib, Secret: TLibHandle;

  function Find(aLibrary: TLibHandle; const aName: String): Pointer;
  begin
    Result := GetProcedureAddress(aLibrary, aName);
    if Result = nil then raise EKeyring.Create('A libsecret instalada não tem a função ' + aName + '.');
  end;

begin
  if Loaded then Exit;
  GLib := LoadLibrary('libglib-2.0.so.0');
  Secret := LoadLibrary('libsecret-1.so.0');
  if (GLib = NilHandle) or (Secret = NilHandle) then
    raise EKeyring.Create('A biblioteca libsecret não está instalada.');
  Pointer(g_hash_table_new) := Find(GLib, 'g_hash_table_new');
  Pointer(g_hash_table_insert) := Find(GLib, 'g_hash_table_insert');
  Pointer(g_hash_table_unref) := Find(GLib, 'g_hash_table_unref');
  Pointer(g_error_free) := Find(GLib, 'g_error_free');
  g_str_hash := Find(GLib, 'g_str_hash');
  g_str_equal := Find(GLib, 'g_str_equal');
  Pointer(secret_password_storev_sync) := Find(Secret, 'secret_password_storev_sync');
  Pointer(secret_password_lookupv_sync) := Find(Secret, 'secret_password_lookupv_sync');
  Pointer(secret_password_free) := Find(Secret, 'secret_password_free');
  Schema := Default(TSecretSchema);
  Schema.Name := 'io.github.assisdantas.ExSQL';
  Schema.Attributes[0].Name := 'account';
  Loaded := True;
end;

function NewAttributes: Pointer;
begin
  Result := g_hash_table_new(g_str_hash, g_str_equal);
  g_hash_table_insert(Result, PChar('account'), PChar(ACCOUNT));
end;

procedure Check(aError: PGError);
var
  Text: String;
begin
  if aError = nil then Exit;
  Text := aError^.Message;
  g_error_free(aError);
  raise EKeyring.Create('O chaveiro do sistema não respondeu: ' + Text);
end;

function ReadKeyringSecret: String;
var
  Attributes: Pointer;
  Error: PGError;
  Value: PChar;
begin
  LoadLibraries;
  Error := nil;
  Attributes := NewAttributes;
  try
    Value := secret_password_lookupv_sync(@Schema, Attributes, nil, Error);
  finally
    g_hash_table_unref(Attributes);
  end;
  Check(Error);
  Result := Value;
  if Assigned(Value) then secret_password_free(Value);
end;

procedure WriteKeyringSecret(const aSecret: String);
var
  Attributes: Pointer;
  Error: PGError;
begin
  LoadLibraries;
  Error := nil;
  Attributes := NewAttributes;
  try
    secret_password_storev_sync(@Schema, Attributes, nil, 'ExSQL', PChar(aSecret), nil, Error);
  finally
    g_hash_table_unref(Attributes);
  end;
  Check(Error);
end;
{$ENDIF}
{$ENDIF}

end.
