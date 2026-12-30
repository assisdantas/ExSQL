unit ufirebirdconn;

{$mode ObjFPC}{$H+}

{ Driver Firebird da SQLDB, com opções da biblioteca cliente por conexão. }

interface

uses
  IBConnection;

type
  TFirebirdConnection = class(TIBConnection)
  private
    FClientConfig: String;
  protected
    procedure DoInternalConnect; override;
  public
    { Linhas no formato do firebird.conf, válidas só para esta conexão. }
    property ClientConfig: String read FClientConfig write FClientConfig;
  end;

implementation

uses
  SyncObjs, ibase60dyn;

const
  isc_dpb_config = 87;

type
  TAttach = function(aStatus: PISC_STATUS; aNameLength: SmallInt; aName: PChar; aHandle: Pisc_db_handle;
    aLength: SmallInt; aParams: PChar): ISC_STATUS; {$IFDEF WINDOWS}stdcall{$ELSE}cdecl{$ENDIF};

var
  Lock: TCriticalSection;
  OldAttach: TAttach = nil;

threadvar
  { Só vale durante DoInternalConnect, na thread que está conectando. }
  PendingConfig: ShortString;

{ A SQLDB monta sozinha os parâmetros da conexão, sem espaço para outros; a
  configuração é acrescentada na chamada à biblioteca. }
function NewAttach(aStatus: PISC_STATUS; aNameLength: SmallInt; aName: PChar; aHandle: Pisc_db_handle;
  aLength: SmallInt; aParams: PChar): ISC_STATUS; {$IFDEF WINDOWS}stdcall{$ELSE}cdecl{$ENDIF};
var
  Params: String;
begin
  SetString(Params, aParams, aLength);
  if PendingConfig <> '' then
    Params := Params + Chr(isc_dpb_config) + Chr(Length(PendingConfig)) + PendingConfig;
  Result := OldAttach(aStatus, aNameLength, aName, aHandle, Length(Params), PChar(Params));
end;

procedure TFirebirdConnection.DoInternalConnect;
begin
  if FClientConfig = '' then
  begin
    inherited DoInternalConnect;
    Exit;
  end;
  { Mantém a biblioteca carregada enquanto a função é trocada e usada. }
  InitialiseIBase60;
  try
    Lock.Enter;
    try
      if Pointer(isc_attach_database) <> Pointer(@NewAttach) then
      begin
        Pointer(OldAttach) := Pointer(isc_attach_database);
        Pointer(isc_attach_database) := @NewAttach;
      end;
    finally
      Lock.Leave;
    end;
    PendingConfig := FClientConfig;
    try
      inherited DoInternalConnect;
    finally
      PendingConfig := '';
    end;
  finally
    ReleaseIBase60;
  end;
end;

initialization
  Lock := TCriticalSection.Create;

finalization
  Lock.Free;

end.
