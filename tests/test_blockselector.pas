unit test_blockselector;

{$mode objfpc}{$H+}

interface

uses
  fpcunit, testregistry, Forms, SynEdit, ublockselector;

type
  TBlockSelectorTest = class(TTestCase)
  private
    FForm: TForm;
    FEditor: TSynEdit;
    FSelector: TSQLBlockSelector;
  protected
    procedure SetUp; override;
    procedure TearDown; override;
  published
    procedure SelecionaSomenteOBloco;
    procedure DigitarNaoSubstituiOBloco;
    procedure ApagarNaoRemoveOBloco;
    procedure SelecaoDoUsuarioContinuaSubstituivel;
  end;

implementation

uses
  SysUtils, Types, SynEditKeyCmds;

procedure TBlockSelectorTest.SetUp;
begin
  FForm := TForm.CreateNew(nil);
  FEditor := TSynEdit.Create(FForm);
  FEditor.Parent := FForm;
  FSelector := TSQLBlockSelector.Create(FForm, FEditor);
  FEditor.Lines.Add('select 1');
  FEditor.Lines.Add('from a');
  FEditor.Lines.Add('');
  FEditor.Lines.Add('select 2');
  FEditor.CaretXY := Point(7, 2);
end;

procedure TBlockSelectorTest.TearDown;
begin
  FForm.Free;
end;

procedure TBlockSelectorTest.SelecionaSomenteOBloco;
begin
  FSelector.SelectBlock;
  AssertEquals('select 1' + LineEnding + 'from a', FEditor.SelText);
  FEditor.CaretXY := Point(1, 4);
  FSelector.SelectBlock;
  AssertEquals('select 2', FEditor.SelText);
end;

procedure TBlockSelectorTest.DigitarNaoSubstituiOBloco;
begin
  FSelector.SelectBlock;
  AssertTrue(FSelector.AutoSelected);
  FEditor.CommandProcessor(ecChar, 'b', nil);
  AssertEquals('select 1', FEditor.Lines[0]);
  AssertEquals('from ab', FEditor.Lines[1]);
end;

procedure TBlockSelectorTest.ApagarNaoRemoveOBloco;
begin
  FSelector.SelectBlock;
  FEditor.CommandProcessor(ecDeleteLastChar, '', nil);
  AssertEquals('select 1', FEditor.Lines[0]);
  { O SynEdit apara o espaço que sobra no fim da linha. }
  AssertEquals('from', Trim(FEditor.Lines[1]));
end;

procedure TBlockSelectorTest.SelecaoDoUsuarioContinuaSubstituivel;
begin
  FSelector.SelectBlock;
  FEditor.BlockBegin := Point(1, 1);
  FEditor.BlockEnd := Point(7, 1);
  AssertFalse(FSelector.AutoSelected);
  FEditor.CommandProcessor(ecChar, 'X', nil);
  AssertEquals('X 1', FEditor.Lines[0]);
end;

initialization
  RegisterTest(TBlockSelectorTest);

end.
