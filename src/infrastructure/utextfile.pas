unit utextfile;

{$mode ObjFPC}{$H+}

{ Lê e grava arquivos de texto preservando codificação e quebras de linha. Dentro
  do ExSQL o texto é sempre UTF-8. }

interface

type
  TTextFormat = record
    Encoding: String;     // nome usado por LConvEncoding; vazio = UTF-8
    LineBreak: String;    // vazio = padrão do sistema
  end;

function LoadTextFile(const aFileName: String; out aFormat: TTextFormat): String;
{ Se o texto não couber na codificação original, grava em UTF-8 e ajusta aFormat. }
procedure SaveTextFile(const aFileName, aText: String; var aFormat: TTextFormat);

implementation

uses
  Classes, SysUtils, LazUTF8, LConvEncoding;

function ReadAll(const aFileName: String): String;
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(aFileName, fmOpenRead or fmShareDenyNone);
  try
    Result := '';
    SetLength(Result, Stream.Size);
    if Result <> '' then
      Stream.ReadBuffer(Result[1], Length(Result));
  finally
    Stream.Free;
  end;
end;

function LoadTextFile(const aFileName: String; out aFormat: TTextFormat): String;
begin
  aFormat := Default(TTextFormat);
  Result := ReadAll(aFileName);

  if Copy(Result, 1, 3) = UTF8BOM then
    aFormat.Encoding := EncodingUTF8BOM
  else if Copy(Result, 1, 2) = UTF16LEBOM then
    aFormat.Encoding := EncodingUCS2LE
  else if Copy(Result, 1, 2) = UTF16BEBOM then
    aFormat.Encoding := EncodingUCS2BE
  else if FindInvalidUTF8Codepoint(PChar(Result), Length(Result)) >= 0 then
  begin
    aFormat.Encoding := GetDefaultTextEncoding;
    { Com o sistema em UTF-8, um texto inválido só pode ser de outra página. }
    if NormalizeEncoding(aFormat.Encoding) = EncodingUTF8 then
      aFormat.Encoding := EncodingCP1252;
  end;
  if aFormat.Encoding <> '' then
    Result := ConvertEncoding(Result, aFormat.Encoding, EncodingUTF8);
  if Copy(Result, 1, 3) = UTF8BOM then
    Delete(Result, 1, 3);

  if Pos(#13#10, Result) > 0 then
    aFormat.LineBreak := #13#10
  else if Pos(#10, Result) > 0 then
    aFormat.LineBreak := #10;
end;

procedure SaveTextFile(const aFileName, aText: String; var aFormat: TTextFormat);
var
  Content, Encoded: String;
  Stream: TFileStream;
begin
  Content := aText;
  if aFormat.LineBreak <> '' then
    Content := AdjustLineBreaks(StringReplace(Content, #13#10, #10, [rfReplaceAll]), tlbsLF);
  if aFormat.LineBreak = #13#10 then
    Content := AdjustLineBreaks(Content, tlbsCRLF);

  Encoded := Content;
  if aFormat.Encoding <> '' then
  begin
    Encoded := ConvertEncoding(Content, EncodingUTF8, aFormat.Encoding);
    if (aFormat.Encoding <> EncodingUTF8BOM) and
       (ConvertEncoding(Encoded, aFormat.Encoding, EncodingUTF8) <> Content) then
    begin
      aFormat.Encoding := '';
      Encoded := Content;
    end;
    if (aFormat.Encoding = EncodingUCS2LE) and (Copy(Encoded, 1, 2) <> UTF16LEBOM) then
      Encoded := UTF16LEBOM + Encoded
    else if (aFormat.Encoding = EncodingUCS2BE) and (Copy(Encoded, 1, 2) <> UTF16BEBOM) then
      Encoded := UTF16BEBOM + Encoded;
  end;

  Stream := TFileStream.Create(aFileName, fmCreate);
  try
    if Encoded <> '' then
      Stream.WriteBuffer(Encoded[1], Length(Encoded));
  finally
    Stream.Free;
  end;
end;

end.
