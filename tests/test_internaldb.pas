unit test_internaldb;

{$mode objfpc}{$H+}

interface

uses
  fpcunit, testregistry;

type
  TInternalDBTest = class(TTestCase)
  private
    FDir, FTarget, FLegacy: String;
    procedure CreateLegacy(const aPassword: String);
    function ReadFile(const aFileName: String): String;
  protected
    procedure SetUp; override;
    procedure TearDown; override;
  published
    procedure ProtegeERecuperaSenha;
    procedure RecusaFormatoDesconhecido;
    procedure CriaBancoNovo;
    procedure MigraBancoAntigo;
    procedure NaoSobrescreveBancoExistente;
    procedure RecusaVersaoMaisNova;
    procedure GravaEditaEExcluiConexao;
    procedure AtualizaBancoDaVersao1;
  end;

{ Volta o banco interno aberto à estrutura da versão 2. }
procedure BackToVersion2;

implementation

uses
  Classes, SysUtils, Contnrs, SQLDB, SQLite3Conn, DCPrijndael, DCPsha256,
  ucredentials, ulegacycipher, uinternaldb, udbtypes, uconnstore;

const
  SENHA = 'sénha "forte" 123';

procedure TInternalDBTest.SetUp;
begin
  FDir := GetTempFileName('', 'exsqldir');
  DeleteFile(FDir);
  ForceDirectories(FDir);
  FTarget := FDir + PathDelim + 'novo.db';
  FLegacy := FDir + PathDelim + 'antigo.db';
end;

procedure TInternalDBTest.TearDown;
begin
  CloseInternalDatabase;
  DeleteFile(FTarget);
  DeleteFile(FLegacy);
  AssertTrue('restou arquivo temporário em ' + FDir, RemoveDir(FDir));
end;

function TInternalDBTest.ReadFile(const aFileName: String): String;
begin
  with TStringStream.Create('') do
  try
    LoadFromFile(aFileName);
    Result := DataString;
  finally
    Free;
  end;
end;

procedure TInternalDBTest.CreateLegacy(const aPassword: String);
var
  Conn: TSQLite3Connection;
  Trans: TSQLTransaction;
begin
  Conn := TSQLite3Connection.Create(nil);
  Trans := TSQLTransaction.Create(nil);
  try
    Conn.DatabaseName := FLegacy;
    Conn.Transaction := Trans;
    Conn.Open;
    Conn.ExecuteDirect('CREATE TABLE type (codtype INTEGER PRIMARY KEY UNIQUE NOT NULL, name TEXT (40))');
    Conn.ExecuteDirect('CREATE TABLE connection (codconn INTEGER PRIMARY KEY NOT NULL UNIQUE, name TEXT (60), ' +
      'host TEXT (40), port INTEGER, library TEXT, charset TEXT, user TEXT (30), password TEXT (100), ' +
      'codtype INTEGER REFERENCES type (codtype), database TEXT)');
    Conn.ExecuteDirect('INSERT INTO type VALUES (3, ''PostgreSQL'')');
    Conn.ExecuteDirect('INSERT INTO connection (name, port, password, codtype) VALUES (''A'', 5432, ''' + aPassword + ''', 3)');
    Conn.ExecuteDirect('INSERT INTO connection (name, codtype) VALUES (''B'', 3)');
    Trans.Commit;
  finally
    Trans.Free;
    Conn.Free;
  end;
end;

function EncryptLegacy(const aText: String): String;
begin
  with TDCP_rijndael.Create(nil) do
  try
    InitStr(LEGACY_CIPHER_KEY, TDCP_sha256);
    Result := EncryptString(aText);
  finally
    Free;
  end;
end;

procedure FreeInfos(aInfos: TObjectList);
begin
  aInfos.OwnsObjects := True;
  aInfos.Free;
end;

procedure TInternalDBTest.ProtegeERecuperaSenha;
begin
  AssertEquals(SENHA, UnprotectSecret(ProtectSecret(SENHA)));
  AssertTrue(IsProtectedSecret(ProtectSecret(SENHA)));
  AssertTrue('a cifra não deve ser determinística', ProtectSecret(SENHA) <> ProtectSecret(SENHA));
  AssertEquals('', ProtectSecret(''));
  AssertEquals('', UnprotectSecret(''));
end;

procedure TInternalDBTest.RecusaFormatoDesconhecido;
begin
  try
    UnprotectSecret('abc');
    Fail('deveria falhar');
  except
    on E: ECredentialError do ;
  end;
  try
    UnprotectSecret(PROTECTED_PREFIX + 'YWJj');
    Fail('deveria falhar');
  except
    on E: ECredentialError do ;
  end;
end;

procedure TInternalDBTest.CriaBancoNovo;
var
  Infos: TObjectList;
begin
  PrepareInternalDatabase(FTarget, FLegacy);
  OpenInternalDatabase(FTarget);
  Infos := LoadConnectionInfos;
  try
    AssertEquals(0, Infos.Count);
  finally
    FreeInfos(Infos);
  end;
  with TSQLQuery.Create(nil) do
  try
    DataBase := MainConn;
    Transaction := MainTrans;
    SQL.Text := 'SELECT COUNT(*) FROM type';
    Open;
    AssertEquals(8, Fields[0].AsInteger);
  finally
    Free;
  end;
end;

procedure TInternalDBTest.MigraBancoAntigo;
var
  Infos: TObjectList;
  OldPassword, Before: String;
begin
  OldPassword := EncryptLegacy(SENHA);
  CreateLegacy(OldPassword);
  Before := ReadFile(FLegacy);

  PrepareInternalDatabase(FTarget, FLegacy);
  AssertTrue('o arquivo antigo não pode mudar', Before = ReadFile(FLegacy));
  AssertEquals('senha antiga ainda no arquivo novo', 0, Pos(OldPassword, ReadFile(FTarget)));

  OpenInternalDatabase(FTarget);
  Infos := LoadConnectionInfos;
  try
    AssertEquals(2, Infos.Count);
    AssertEquals('A', TConnectionInfo(Infos[0]).aName);
    AssertEquals(5432, TConnectionInfo(Infos[0]).aPort);
    AssertEquals(SENHA, UnprotectSecret(TConnectionInfo(Infos[0]).aPassword));
    AssertEquals('', TConnectionInfo(Infos[1]).aPassword);
  finally
    FreeInfos(Infos);
  end;
end;

procedure TInternalDBTest.NaoSobrescreveBancoExistente;
var
  Before: String;
begin
  PrepareInternalDatabase(FTarget, FLegacy);
  Before := ReadFile(FTarget);
  CreateLegacy(EncryptLegacy(SENHA));
  PrepareInternalDatabase(FTarget, FLegacy);
  AssertTrue(Before = ReadFile(FTarget));
end;

procedure TInternalDBTest.RecusaVersaoMaisNova;
begin
  PrepareInternalDatabase(FTarget, FLegacy);
  OpenInternalDatabase(FTarget);
  MainConn.ExecuteDirect('PRAGMA user_version = 99');
  MainTrans.Commit;
  try
    OpenInternalDatabase(FTarget);
    Fail('deveria falhar');
  except
    on E: EInternalDatabase do ;
  end;
end;

procedure TInternalDBTest.GravaEditaEExcluiConexao;
var
  Info: TConnectionInfo;
  Infos: TObjectList;
begin
  PrepareInternalDatabase(FTarget, FLegacy);
  OpenInternalDatabase(FTarget);
  Info := TConnectionInfo.Create;
  try
    Info.aName := 'Teste';
    Info.aCodType := 6;
    Info.aPassword := ProtectSecret(SENHA);
    InsertConnection(Info);

    Info.aCodConn := 1;
    Info.aName := 'Renomeada';
    Info.aGroup := 'Produção';
    Info.aFavorite := True;
    Info.aPassword := '';
    UpdateConnection(Info);
  finally
    Info.Free;
  end;

  Infos := LoadConnectionInfos;
  try
    AssertEquals(1, Infos.Count);
    AssertEquals('Renomeada', TConnectionInfo(Infos[0]).aName);
    AssertEquals('Produção', TConnectionInfo(Infos[0]).aGroup);
    AssertTrue(TConnectionInfo(Infos[0]).aFavorite);
    AssertEquals('senha vazia mantém a gravada', SENHA, UnprotectSecret(TConnectionInfo(Infos[0]).aPassword));
  finally
    FreeInfos(Infos);
  end;

  DeleteConnection(1);
  Infos := LoadConnectionInfos;
  try
    AssertEquals(0, Infos.Count);
  finally
    FreeInfos(Infos);
  end;
end;

procedure BackToVersion2;
const
  ADDED: array[0..6] of String = ('CODCONN', 'SESSION', 'STATUS', 'DURATIONMS', 'ROWCOUNT', 'ERRORTEXT', 'CHANGED');
var
  i: Integer;
begin
  MainConn.ExecuteDirect('DROP INDEX IXHISTORYCONN');
  for i := Low(ADDED) to High(ADDED) do
    MainConn.ExecuteDirect('ALTER TABLE HISTORY DROP COLUMN ' + ADDED[i]);
  MainConn.ExecuteDirect('DROP TABLE SAVEDSQL');
  MainConn.ExecuteDirect('ALTER TABLE connection DROP COLUMN tlsmode');
  MainConn.ExecuteDirect('ALTER TABLE connection DROP COLUMN cafile');
end;

procedure TInternalDBTest.AtualizaBancoDaVersao1;
var
  Infos: TObjectList;
begin
  PrepareInternalDatabase(FTarget, FLegacy);
  OpenInternalDatabase(FTarget);
  { Volta à estrutura anterior, sem grupo e favorita. }
  BackToVersion2;
  MainConn.ExecuteDirect('ALTER TABLE connection DROP COLUMN groupname');
  MainConn.ExecuteDirect('ALTER TABLE connection DROP COLUMN favorite');
  MainConn.ExecuteDirect('INSERT INTO connection (name, codtype) VALUES (''Antiga'', 6)');
  MainConn.ExecuteDirect('PRAGMA user_version = 1');
  MainTrans.Commit;
  CloseInternalDatabase;

  PrepareInternalDatabase(FTarget, FLegacy);
  OpenInternalDatabase(FTarget);
  Infos := LoadConnectionInfos;
  try
    AssertEquals(1, Infos.Count);
    AssertEquals('Antiga', TConnectionInfo(Infos[0]).aName);
    AssertEquals('', TConnectionInfo(Infos[0]).aGroup);
    AssertFalse(TConnectionInfo(Infos[0]).aFavorite);
    AssertTrue('mantém o comportamento anterior', TConnectionInfo(Infos[0]).aTLS = tlsDefault);
  finally
    FreeInfos(Infos);
  end;
end;

initialization
  RegisterTest(TInternalDBTest);

end.
