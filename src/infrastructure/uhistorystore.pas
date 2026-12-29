unit uhistorystore;

{$mode ObjFPC}{$H+}

{ Histórico de execuções no banco interno. O texto é guardado como foi escrito,
  exceto por senhas, que nunca são gravadas. }

interface

uses
  udbtypes;

const
  { Textos maiores ficam só com o começo. }
  MAX_HISTORY_TEXT = 1024 * 1024;
  PREVIEW_LENGTH = 200;

type
  THistoryStatus = (hsUnknown, hsSuccess, hsError, hsCanceled);
  { Um texto alterado não pode ser executado de novo como está. }
  THistoryChange = (hcNone, hcMasked, hcTruncated);

  THistoryEntry = record
    Code: Int64;
    ConnCode: Integer;      // 0 = conexão já excluída
    ConnName: String;
    DBType: TDBType;        // usado só ao gravar, para reconhecer senhas
    Session: String;        // aba que executou
    Started: String;        // aaaa-mm-dd hh:nn:ss
    Status: THistoryStatus;
    DurationMs: Int64;      // -1 = desconhecido
    Rows: Int64;            // -1 = desconhecido
    ErrorText: String;
    SQL: String;            // em LoadHistory, só o começo
    Change: THistoryChange;
  end;
  THistoryEntries = array of THistoryEntry;

  { Campos vazios não filtram. }
  THistoryFilter = record
    ConnCode: Integer;
    Session: String;
    Text: String;
    Status: THistoryStatus;
  end;

{ Falhas são registradas no log: o histórico não pode impedir uma execução. }
procedure AddHistoryEntry(const aEntry: THistoryEntry);
{ Da mais recente para a mais antiga. }
function LoadHistory(const aFilter: THistoryFilter; aMaxRows: Integer): THistoryEntries;
function LoadHistoryText(aCode: Int64): String;
procedure DeleteHistoryEntry(aCode: Int64);
{ Considera só a conexão e a aba do filtro. }
procedure ClearHistory(const aFilter: THistoryFilter);
{ Exclui o que tem mais de aDays dias; 0 mantém tudo. }
procedure PurgeHistory(aDays: Integer);

implementation

uses
  SysUtils, SQLDB, LazUTF8, uinternaldb, usqlsecrets, ulog;

function NewQuery(const aSQL: String): TSQLQuery;
begin
  Result := TSQLQuery.Create(nil);
  Result.DataBase := MainConn;
  Result.Transaction := MainTrans;
  Result.PacketRecords := -1;
  Result.SQL.Text := aSQL;
end;

procedure AddHistoryEntry(const aEntry: THistoryEntry);
var
  Query: TSQLQuery;
  Content, ErrorText: String;
  Change: THistoryChange;
  Masked: Boolean;
begin
  try
    Change := hcNone;
    ErrorText := aEntry.ErrorText;
    Content := MaskSecrets(aEntry.SQL, aEntry.DBType, Masked);
    if Masked then
    begin
      Change := hcMasked;
      { A mensagem do banco pode repetir um trecho do comando. }
      if ErrorText <> '' then ErrorText := 'Mensagem omitida, pois o comando contém uma senha.';
    end;
    if Length(Content) > MAX_HISTORY_TEXT then
    begin
      Content := Copy(Content, 1, MAX_HISTORY_TEXT);
      UTF8FixBroken(Content);
      Change := hcTruncated;
    end;
    Query := NewQuery('INSERT INTO HISTORY (CONNNAME, SQLTEXT, EXECDATE, CODCONN, SESSION, STATUS, DURATIONMS, ' +
      'ROWCOUNT, ERRORTEXT, CHANGED) VALUES (:CONNNAME, :SQLTEXT, :EXECDATE, :CODCONN, :SESSION, :STATUS, :DURATIONMS, ' +
      ':ROWCOUNT, :ERRORTEXT, :CHANGED)');
    try
      Query.ParamByName('CONNNAME').AsString := aEntry.ConnName;
      Query.ParamByName('SQLTEXT').AsString := Content;
      Query.ParamByName('EXECDATE').AsString := aEntry.Started;
      Query.ParamByName('CODCONN').AsInteger := aEntry.ConnCode;
      Query.ParamByName('SESSION').AsString := aEntry.Session;
      Query.ParamByName('STATUS').AsInteger := Ord(aEntry.Status);
      Query.ParamByName('DURATIONMS').AsLargeInt := aEntry.DurationMs;
      Query.ParamByName('ROWCOUNT').AsLargeInt := aEntry.Rows;
      Query.ParamByName('ERRORTEXT').AsString := ErrorText;
      Query.ParamByName('CHANGED').AsInteger := Ord(Change);
      Query.ExecSQL;
      MainTrans.CommitRetaining;
    finally
      Query.Free;
    end;
  except
    on E: Exception do
      LogError('Falha ao gravar o histórico: ' + E.Message);
  end;
end;

function ScopeClause(const aFilter: THistoryFilter): String;
begin
  Result := '1 = 1';
  if aFilter.ConnCode <> 0 then Result := Result + ' AND CODCONN = :CODCONN';
  if aFilter.Session <> '' then Result := Result + ' AND SESSION = :SESSION';
end;

procedure SetScope(aQuery: TSQLQuery; const aFilter: THistoryFilter);
begin
  if aFilter.ConnCode <> 0 then aQuery.ParamByName('CODCONN').AsInteger := aFilter.ConnCode;
  if aFilter.Session <> '' then aQuery.ParamByName('SESSION').AsString := aFilter.Session;
end;

function LoadHistory(const aFilter: THistoryFilter; aMaxRows: Integer): THistoryEntries;
var
  Query: TSQLQuery;
  Content: String;
  i: Integer;
begin
  Result := nil;
  Content := 'SELECT CODHIST, CONNNAME, EXECDATE, CODCONN, SESSION, STATUS, DURATIONMS, ROWCOUNT, ERRORTEXT, CHANGED, ' +
    'SUBSTR(SQLTEXT, 1, ' + IntToStr(PREVIEW_LENGTH) + ') PREVIEW FROM HISTORY WHERE ' + ScopeClause(aFilter);
  if aFilter.Text <> '' then Content := Content + ' AND SQLTEXT LIKE :SEARCH ESCAPE ''~''';
  if aFilter.Status <> hsUnknown then Content := Content + ' AND STATUS = :STATUS';
  Query := NewQuery(Content + ' ORDER BY CODHIST DESC LIMIT :MAXROWS');
  try
    SetScope(Query, aFilter);
    if aFilter.Text <> '' then
    begin
      Content := StringReplace(aFilter.Text, '~', '~~', [rfReplaceAll]);
      Content := StringReplace(Content, '%', '~%', [rfReplaceAll]);
      Content := StringReplace(Content, '_', '~_', [rfReplaceAll]);
      Query.ParamByName('SEARCH').AsString := '%' + Content + '%';
    end;
    if aFilter.Status <> hsUnknown then Query.ParamByName('STATUS').AsInteger := Ord(aFilter.Status);
    Query.ParamByName('MAXROWS').AsInteger := aMaxRows;
    Query.Open;
    SetLength(Result, Query.RecordCount);
    for i := 0 to High(Result) do
    begin
      Result[i] := Default(THistoryEntry);
      Result[i].Code := Query.FieldByName('CODHIST').AsLargeInt;
      Result[i].ConnCode := Query.FieldByName('CODCONN').AsInteger;
      Result[i].ConnName := Query.FieldByName('CONNNAME').AsString;
      Result[i].Session := Query.FieldByName('SESSION').AsString;
      Result[i].Started := Query.FieldByName('EXECDATE').AsString;
      Result[i].Status := THistoryStatus(Query.FieldByName('STATUS').AsInteger);
      Result[i].DurationMs := Query.FieldByName('DURATIONMS').AsLargeInt;
      Result[i].Rows := Query.FieldByName('ROWCOUNT').AsLargeInt;
      Result[i].ErrorText := Query.FieldByName('ERRORTEXT').AsString;
      Result[i].Change := THistoryChange(Query.FieldByName('CHANGED').AsInteger);
      Result[i].SQL := Query.FieldByName('PREVIEW').AsString;
      Query.Next;
    end;
  finally
    Query.Free;
  end;
end;

function LoadHistoryText(aCode: Int64): String;
var
  Query: TSQLQuery;
begin
  Query := NewQuery('SELECT SQLTEXT FROM HISTORY WHERE CODHIST = :CODHIST');
  try
    Query.ParamByName('CODHIST').AsLargeInt := aCode;
    Query.Open;
    Result := Query.Fields[0].AsString;
  finally
    Query.Free;
  end;
end;

procedure Run(aQuery: TSQLQuery);
begin
  try
    aQuery.ExecSQL;
    MainTrans.CommitRetaining;
  finally
    aQuery.Free;
  end;
end;

procedure DeleteHistoryEntry(aCode: Int64);
var
  Query: TSQLQuery;
begin
  Query := NewQuery('DELETE FROM HISTORY WHERE CODHIST = :CODHIST');
  Query.ParamByName('CODHIST').AsLargeInt := aCode;
  Run(Query);
end;

procedure ClearHistory(const aFilter: THistoryFilter);
var
  Query: TSQLQuery;
begin
  Query := NewQuery('DELETE FROM HISTORY WHERE ' + ScopeClause(aFilter));
  SetScope(Query, aFilter);
  Run(Query);
end;

procedure PurgeHistory(aDays: Integer);
var
  Query: TSQLQuery;
begin
  if aDays <= 0 then Exit;
  Query := NewQuery('DELETE FROM HISTORY WHERE EXECDATE < :LIMITDATE');
  Query.ParamByName('LIMITDATE').AsString := FormatDateTime('yyyy"-"mm"-"dd hh":"nn":"ss', Now - aDays);
  Run(Query);
end;

end.
