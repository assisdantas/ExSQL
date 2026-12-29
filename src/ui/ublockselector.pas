unit ublockselector;

{$mode ObjFPC}{$H+}

{ Seleciona o bloco SQL sob o cursor alguns segundos após um clique, para que
  "Executar" rode só esse bloco. A seleção automática nunca é substituída pela
  digitação: ao editar, ela é desfeita antes. }

interface

uses
  Classes, ExtCtrls, LCLType, SynEdit, SynEditTypes, SynEditKeyCmds;

type
  TSQLBlockSelector = class(TComponent)
  private
    FEditor: TSynEdit;
    FTimer: TTimer;
    FSelecting: Boolean;
    FAutoSelected: Boolean;
    procedure TimerTick(Sender: TObject);
    procedure SelectionChanged(Sender: TObject; Changes: TSynStatusChanges);
    procedure BeforeCommand(Sender: TObject; AfterProcessing: Boolean; var Handled: Boolean;
      var Command: TSynEditorCommand; var AChar: TUTF8Char; Data: Pointer; HandlerData: Pointer);
  public
    { aOwner deve ser o dono do editor; crie este objeto depois do editor. }
    constructor Create(aOwner: TComponent; aEditor: TSynEdit); reintroduce;
    destructor Destroy; override;
    procedure EditorClick(Sender: TObject);
    procedure SelectBlock;
    { Chamar antes de alterar o texto por fora dos comandos do editor. }
    procedure DiscardAutoSelection;
    property AutoSelected: Boolean read FAutoSelected;
  end;

implementation

uses
  SysUtils, Types;

constructor TSQLBlockSelector.Create(aOwner: TComponent; aEditor: TSynEdit);
begin
  inherited Create(aOwner);
  FEditor := aEditor;
  FTimer := TTimer.Create(Self);
  FTimer.Enabled := False;
  FTimer.Interval := 3000;
  FTimer.OnTimer := @TimerTick;
  FEditor.RegisterStatusChangedHandler(@SelectionChanged, [scSelection]);
  FEditor.RegisterCommandHandler(@BeforeCommand, nil, [hcfPreExec]);
end;

destructor TSQLBlockSelector.Destroy;
begin
  FEditor.UnregisterCommandHandler(@BeforeCommand);
  FEditor.UnRegisterStatusChangedHandler(@SelectionChanged);
  inherited Destroy;
end;

procedure TSQLBlockSelector.EditorClick(Sender: TObject);
begin
  FTimer.Enabled := False;
  FTimer.Enabled := Trim(FEditor.Text) <> '';
end;

procedure TSQLBlockSelector.TimerTick(Sender: TObject);
begin
  FTimer.Enabled := False;
  { Não substitui uma seleção feita pelo usuário. }
  if not FEditor.SelAvail then
    SelectBlock;
end;

procedure TSQLBlockSelector.SelectBlock;
var
  StartLine, EndLine: Integer;
begin
  StartLine := FEditor.CaretY;
  EndLine := StartLine;
  if (StartLine > FEditor.Lines.Count) or (Trim(FEditor.Lines[StartLine - 1]) = '') then Exit;

  while (StartLine > 1) and (Trim(FEditor.Lines[StartLine - 2]) <> '') do
    Dec(StartLine);
  while (EndLine < FEditor.Lines.Count) and (Trim(FEditor.Lines[EndLine]) <> '') do
    Inc(EndLine);

  FSelecting := True;
  try
    FEditor.BlockBegin := Point(1, StartLine);
    FEditor.BlockEnd := Point(Length(FEditor.Lines[EndLine - 1]) + 1, EndLine);
    FAutoSelected := True;
  finally
    FSelecting := False;
  end;
end;

procedure TSQLBlockSelector.DiscardAutoSelection;
begin
  FTimer.Enabled := False;
  if not FAutoSelected then Exit;
  FAutoSelected := False;
  FEditor.BlockBegin := FEditor.LogicalCaretXY;
  FEditor.BlockEnd := FEditor.LogicalCaretXY;
end;

procedure TSQLBlockSelector.SelectionChanged(Sender: TObject; Changes: TSynStatusChanges);
begin
  if not FSelecting then
    FAutoSelected := False;
end;

procedure TSQLBlockSelector.BeforeCommand(Sender: TObject; AfterProcessing: Boolean; var Handled: Boolean;
  var Command: TSynEditorCommand; var AChar: TUTF8Char; Data: Pointer; HandlerData: Pointer);
begin
  FTimer.Enabled := False;
  { Recortar age de propósito sobre a seleção visível. }
  if (Command >= ecEditCommandFirst) and (Command <= ecEditCommandLast) and (Command <> ecCut) then
    DiscardAutoSelection;
end;

end.
