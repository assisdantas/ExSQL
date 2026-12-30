unit uexplorer;

{$mode ObjFPC}{$H+}

{ Nós da árvore abaixo de uma conexão. Tudo é lido só quando expandido. }

interface

uses
  Classes, SysUtils, ComCtrls, udbtypes, umetadata, ucatalog;

type
  { Dados de um nó. Mensagens, como "Carregando...", não têm dados. }
  TExplorerEntry = class
  public
    Item: TCatalogItem;         // objeto do nó; nil nas categorias
    { Lista mostrada dentro do nó; ckNone se ele só agrupa categorias. }
    ListKind: TCatalogKind;
    Schema, Parent: String;
    destructor Destroy; override;
  end;

{ Refaz tudo abaixo do nó da conexão. }
procedure FillExplorer(aNode: TTreeNode; aService: TMetadataService);
{ Chamar antes de expandir um nó: preenche ou pede o conteúdo. }
procedure PrepareNode(aNode: TTreeNode; aService: TMetadataService);
{ Preenche os nós que aguardavam a lista aKey. }
procedure ListArrived(aNode: TTreeNode; aService: TMetadataService; const aKey: String);
{ Relê a categoria do nó ou a que o contém; False se não houver nenhuma. }
function RefreshNode(aNode: TTreeNode; aService: TMetadataService): Boolean;
function NodeItem(aNode: TTreeNode): TCatalogItem;

implementation

uses
  uicons;

const
  LOADING_TEXT = 'Carregando...';
  KIND_ICONS: array[TCatalogKind] of String = ('', 'schema', 'table', 'table', 'view', 'mat-view', 'sequence', 'trigger',
    'procedure', 'function', 'package', 'synonym', 'database', 'user', 'column', 'key', 'constraint', 'index', 'grant');

destructor TExplorerEntry.Destroy;
begin
  Item.Free;
  inherited Destroy;
end;

function EntryOf(aNode: TTreeNode): TExplorerEntry;
begin
  Result := nil;
  if Assigned(aNode) and (TObject(aNode.Data) is TExplorerEntry) then
    Result := TExplorerEntry(aNode.Data);
end;

function NodeItem(aNode: TTreeNode): TCatalogItem;
begin
  Result := nil;
  if Assigned(EntryOf(aNode)) then
    Result := EntryOf(aNode).Item;
end;

function IsWaiting(aNode: TTreeNode): Boolean;
begin
  Result := (aNode.Count = 1) and not Assigned(aNode.Items[0].Data) and (aNode.Items[0].Text = LOADING_TEXT);
end;

function AddNode(aParent: TTreeNode; const aText, aIcon: String): TTreeNode;
begin
  Result := TTreeNodes(aParent.Owner).AddChild(aParent, aText);
  Result.ImageIndex := IconIndex(aIcon);
  Result.SelectedIndex := Result.ImageIndex;
end;

procedure AddList(aParent: TTreeNode; aKind: TCatalogKind; const aSchema, aObject: String);
var
  Node: TTreeNode;
  Entry: TExplorerEntry;
begin
  Node := AddNode(aParent, KIND_TITLES[aKind], 'category');
  Entry := TExplorerEntry.Create;
  Node.Data := Entry;
  Entry.ListKind := aKind;
  Entry.Schema := aSchema;
  Entry.Parent := aObject;
  AddNode(Node, LOADING_TEXT, 'loading');
end;

procedure AddLists(aParent: TTreeNode; aKinds: TCatalogKinds; const aSchema, aObject: String);
var
  Kind: TCatalogKind;
begin
  for Kind in aKinds do
    AddList(aParent, Kind, aSchema, aObject);
end;

procedure AddItem(aParent: TTreeNode; aItem: TCatalogItem; aService: TMetadataService);
var
  Node: TTreeNode;
  Entry: TExplorerEntry;
  Caption: String;
begin
  Caption := aItem.Name;
  if aItem.Detail <> '' then
    { O detalhe de uma regra pode ter várias linhas. }
    Caption := Caption + ' : ' + StringReplace(AdjustLineBreaks(aItem.Detail, tlbsLF), #10, ' ', [rfReplaceAll]);
  if (aItem.Kind = ckSchema) and (aItem.Name = aService.DefaultSchema) then
    Caption := Caption + ' (padrão)';
  Node := AddNode(aParent, Caption, KIND_ICONS[aItem.Kind]);
  Entry := TExplorerEntry.Create;
  Node.Data := Entry;
  Entry.Item := aItem.Clone;
  if aItem.Kind = ckUser then
  begin
    Entry.ListKind := ckGrant;
    Entry.Parent := aItem.Name;
  end;
  if (aItem.Kind = ckSchema) or (ObjectKinds(aService.Info.DBType, aItem.Kind) <> []) then
    AddNode(Node, LOADING_TEXT, 'loading');
end;

procedure FillExplorer(aNode: TTreeNode; aService: TMetadataService);
var
  Schemas: TList;
  i: Integer;
begin
  aNode.TreeNodes.BeginUpdate;
  try
    aNode.DeleteChildren;
    if HasSchemas(aService.Info.DBType) then
    begin
      if aService.ListError(ckSchema, '', '') <> '' then
        AddNode(aNode, '(erro: ' + aService.ListError(ckSchema, '', '') + ')', 'warning');
      Schemas := aService.Items(ckSchema, '', '');
      if Assigned(Schemas) then
        for i := 0 to Schemas.Count - 1 do
        begin
          AddItem(aNode, TCatalogItem(Schemas[i]), aService);
          if TCatalogItem(Schemas[i]).Name = aService.DefaultSchema then
            aNode.Items[aNode.Count - 1].Expand(False);
        end;
    end
    else
      AddLists(aNode, SchemaKinds(aService.Info.DBType), '', '');
    AddLists(aNode, ServerKinds(aService.Info.DBType), '', '');
  finally
    aNode.TreeNodes.EndUpdate;
  end;
end;

procedure FillList(aNode: TTreeNode; aEntry: TExplorerEntry; aService: TMetadataService);
var
  List: TList;
  Error: String;
  i: Integer;
begin
  List := aService.Items(aEntry.ListKind, aEntry.Schema, aEntry.Parent);
  if not Assigned(List) then
  begin
    aService.Request(aEntry.ListKind, aEntry.Schema, aEntry.Parent);
    Exit;
  end;
  Error := aService.ListError(aEntry.ListKind, aEntry.Schema, aEntry.Parent);
  aNode.TreeNodes.BeginUpdate;
  try
    for i := 0 to List.Count - 1 do
      AddItem(aNode, TCatalogItem(List[i]), aService);
    if Error <> '' then
      AddNode(aNode, '(erro: ' + Error + ')', 'warning')
    else if List.Count = 0 then
      AddNode(aNode, '(vazio)', '');
    { Só agora, para o nó não se recolher por ficar sem filhos. }
    aNode.Items[0].Delete;
    if not Assigned(aEntry.Item) and (Error = '') then
      aNode.Text := KIND_TITLES[aEntry.ListKind] + ' (' + IntToStr(List.Count) + ')';
  finally
    aNode.TreeNodes.EndUpdate;
  end;
end;

procedure PrepareNode(aNode: TTreeNode; aService: TMetadataService);
var
  Entry: TExplorerEntry;
  Kinds: TCatalogKinds;
begin
  Entry := EntryOf(aNode);
  if not Assigned(Entry) or not IsWaiting(aNode) then Exit;
  if Entry.ListKind <> ckNone then
  begin
    FillList(aNode, Entry, aService);
    Exit;
  end;
  aNode.TreeNodes.BeginUpdate;
  try
    if Entry.Item.Kind = ckSchema then
      AddLists(aNode, SchemaKinds(aService.Info.DBType), Entry.Item.Name, '')
    else
    begin
      { Colunas primeiro. }
      Kinds := ObjectKinds(aService.Info.DBType, Entry.Item.Kind);
      AddLists(aNode, Kinds - [ckTrigger], Entry.Item.Schema, Entry.Item.Name);
      AddLists(aNode, Kinds * [ckTrigger], Entry.Item.Schema, Entry.Item.Name);
    end;
    aNode.Items[0].Delete;
  finally
    aNode.TreeNodes.EndUpdate;
  end;
end;

procedure ListArrived(aNode: TTreeNode; aService: TMetadataService; const aKey: String);
var
  Entry: TExplorerEntry;
  Child: TTreeNode;
begin
  Entry := EntryOf(aNode);
  if Assigned(Entry) and (Entry.ListKind <> ckNone) then
  begin
    if IsWaiting(aNode) and (TMetadataService.ListKey(Entry.ListKind, Entry.Schema, Entry.Parent) = aKey) then
      FillList(aNode, Entry, aService);
  end;
  Child := aNode.GetFirstChild;
  while Assigned(Child) do
  begin
    if Child.Count > 0 then ListArrived(Child, aService, aKey);
    Child := Child.GetNextSibling;
  end;
end;

function RefreshNode(aNode: TTreeNode; aService: TMetadataService): Boolean;
var
  Entry: TExplorerEntry;
begin
  while Assigned(aNode) and not (Assigned(EntryOf(aNode)) and (EntryOf(aNode).ListKind <> ckNone)) do
    aNode := aNode.Parent;
  Result := Assigned(aNode);
  if not Result then Exit;
  Entry := EntryOf(aNode);
  aNode.TreeNodes.BeginUpdate;
  try
    while aNode.Count > 1 do aNode.Items[aNode.Count - 1].Delete;
    if aNode.Count = 1 then
    begin
      AddNode(aNode, LOADING_TEXT, 'loading');
      aNode.Items[0].Delete;
    end;
  finally
    aNode.TreeNodes.EndUpdate;
  end;
  aService.RefreshList(Entry.ListKind, Entry.Schema, Entry.Parent);
  { O autocompletar usa uma lista própria de tabelas e views. }
  if Entry.ListKind in RELATION_KINDS then
    aService.RefreshList(ckRelation, Entry.Schema, '');
end;

end.
