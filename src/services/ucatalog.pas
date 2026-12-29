unit ucatalog;

{$mode ObjFPC}{$H+}

{ Objetos de cada banco: consultas ao catálogo, geração de SELECT e de DDL.

  Toda consulta devolve três colunas de texto: nome, detalhe e identificação. O
  detalhe de colunas, chaves e regras é escrito na sintaxe do próprio banco, e
  assim serve tanto à árvore quanto à montagem do CREATE TABLE nos bancos que
  não oferecem o DDL pronto. }

interface

uses
  Classes, SysUtils, Contnrs, DB, udbtypes, udbsession;

type
  TCatalogKind = (ckNone, ckSchema, ckRelation,
    ckTable, ckView, ckMatView, ckSequence, ckTrigger, ckProcedure, ckFunction, ckPackage, ckSynonym, ckDatabase, ckUser,
    ckColumn, ckKey, ckConstraint, ckIndex, ckGrant);
  TCatalogKinds = set of TCatalogKind;

  { skOpen e skCopyDDL geram o mesmo texto; só o destino muda. }
  TScriptKind = (skSelect, skOpen, skDDL, skCopyDDL, skInsert, skUpdate, skDelete);

  TCatalogItem = class
  public
    Kind: TCatalogKind;
    Schema: String;     // vazio nos bancos sem schema
    Parent: String;     // tabela ou usuário a que pertence
    Name: String;
    Detail: String;
    { Rotinas e triggers do PostgreSQL: oid. Índices: comando que os cria. }
    Id: String;
    constructor Create(aKind: TCatalogKind; const aSchema, aParent, aName: String);
    function Clone: TCatalogItem;
  end;

const
  RELATION_KINDS = [ckTable, ckView, ckMatView];

  KIND_TITLES: array[TCatalogKind] of String = ('', 'Schemas', '', 'Tabelas', 'Views', 'Views materializadas',
    'Sequências', 'Triggers', 'Procedures', 'Funções', 'Packages', 'Sinônimos', 'Bancos de dados', 'Usuários', 'Colunas', 'Chaves',
    'Regras CHECK', 'Índices', 'Permissões');

function HasSchemas(aType: TDBType): Boolean;
{ Categorias de um schema, ou da conexão nos bancos sem schema. }
function SchemaKinds(aType: TDBType): TCatalogKinds;
{ Categorias dentro de um objeto. }
function ObjectKinds(aType: TDBType; aKind: TCatalogKind): TCatalogKinds;
{ Categorias da conexão inteira, fora dos schemas. }
function ServerKinds(aType: TDBType): TCatalogKinds;
function CanScript(aType: TDBType; aItem: TCatalogItem; aScript: TScriptKind): Boolean;
{ Nome delimitado, com o schema quando não for o padrão da conexão. }
function QualifiedName(aType: TDBType; const aSchema, aName, aDefaultSchema: String): String;

{ Leituras no banco; a sessão deve estar aberta. O chamador é dono da lista. }
function LoadCatalog(aSession: TDBSession; aKind: TCatalogKind; const aSchema, aParent: String): TObjectList;
{ Tabelas conforme o driver, para quando o catálogo não puder ser lido. }
function LoadDriverRelations(aSession: TDBSession): TObjectList;
function LoadDefaultSchema(aSession: TDBSession): String;
function BuildScript(aSession: TDBSession; aItem: TCatalogItem; aScript: TScriptKind; const aDefaultSchema: String): String;

function FriendlyFieldTypeName(aType: TFieldType): String;

implementation

uses
  StrUtils, TypInfo, SQLDB, uconnfactory, uqueryexec;

function FriendlyFieldTypeName(aType: TFieldType): String;
begin
  Result := GetEnumName(TypeInfo(TFieldType), Ord(aType));
  if LowerCase(Copy(Result, 1, 2)) = 'ft' then
    Delete(Result, 1, 2);
end;

constructor TCatalogItem.Create(aKind: TCatalogKind; const aSchema, aParent, aName: String);
begin
  inherited Create;
  Kind := aKind;
  Schema := aSchema;
  Parent := aParent;
  Name := aName;
end;

function TCatalogItem.Clone: TCatalogItem;
begin
  Result := TCatalogItem.Create(Kind, Schema, Parent, Name);
  Result.Detail := Detail;
  Result.Id := Id;
end;

function HasSchemas(aType: TDBType): Boolean;
begin
  Result := aType in [dbPostgres, dbMySQL, dbMariaDB, dbMSSQL, dbOracle];
end;

function SchemaKinds(aType: TDBType): TCatalogKinds;
begin
  case aType of
    dbSQLite3: Result := [ckTable, ckView, ckTrigger];
    dbPostgres: Result := [ckTable, ckView, ckMatView, ckSequence, ckTrigger, ckProcedure, ckFunction];
    dbMySQL: Result := [ckTable, ckView, ckTrigger, ckProcedure, ckFunction];
    dbMariaDB: Result := [ckTable, ckView, ckSequence, ckTrigger, ckProcedure, ckFunction];
    dbFirebird: Result := [ckTable, ckView, ckSequence, ckTrigger, ckProcedure, ckFunction, ckPackage];
    dbMSSQL: Result := [ckTable, ckView, ckSequence, ckTrigger, ckProcedure, ckFunction, ckSynonym];
    dbOracle: Result := [ckTable, ckView, ckMatView, ckSequence, ckTrigger, ckProcedure, ckFunction, ckPackage, ckSynonym];
    else Result := [ckTable];
  end;
end;

function ObjectKinds(aType: TDBType; aKind: TCatalogKind): TCatalogKinds;
begin
  Result := [];
  case aKind of
    ckTable:
      case aType of
        dbODBC, dbUnknown: Result := [ckColumn];
        { O SQLite só guarda as regras CHECK no texto do CREATE TABLE. }
        dbSQLite3: Result := [ckColumn, ckKey, ckIndex, ckTrigger];
        else Result := [ckColumn, ckKey, ckConstraint, ckIndex, ckTrigger];
      end;
    ckView:
      begin
        Result := [ckColumn];
        if not (aType in [dbMySQL, dbMariaDB, dbODBC]) then Include(Result, ckTrigger);
      end;
    ckMatView: Result := [ckColumn, ckIndex];
    ckUser: Result := [ckGrant];
  end;
end;

function ServerKinds(aType: TDBType): TCatalogKinds;
begin
  Result := [];
  if not (aType in [dbSQLite3, dbODBC, dbUnknown]) then Result := [ckUser];
  { No MySQL e no MariaDB os bancos são os próprios schemas; nos demais, uma
    conexão não enxerga os outros bancos. }
  if aType in [dbPostgres, dbMSSQL] then Include(Result, ckDatabase);
end;

function CanScript(aType: TDBType; aItem: TCatalogItem; aScript: TScriptKind): Boolean;
begin
  Result := False;
  if not Assigned(aItem) then Exit;
  if aScript in [skSelect, skOpen] then
    Result := aItem.Kind in RELATION_KINDS
  else if aScript in [skInsert, skUpdate, skDelete] then
    Result := aItem.Kind = ckTable
  else if aItem.Kind = ckIndex then
    Result := aItem.Id <> ''
  else
    Result := (aItem.Kind in [ckTable..ckSynonym]) and not (aType in [dbODBC, dbUnknown]);
end;

function QualifiedName(aType: TDBType; const aSchema, aName, aDefaultSchema: String): String;
begin
  Result := QuoteIdentifier(aType, aName);
  if (aSchema <> '') and (aSchema <> aDefaultSchema) then
    Result := QuoteIdentifier(aType, aSchema) + '.' + Result;
end;

function Literal(aType: TDBType; const aText: String): String;
begin
  Result := StringReplace(aText, '''', '''''', [rfReplaceAll]);
  if aType in [dbMySQL, dbMariaDB] then
    Result := StringReplace(Result, '\', '\\', [rfReplaceAll]);
  Result := '''' + Result + '''';
  if aType = dbMSSQL then Result := 'N' + Result;
end;

{ Troca {s} e {o} pelo schema e pelo objeto, como textos SQL. }
function Fill(aType: TDBType; const aSQL, aSchema, aObject: String): String;
var
  i: Integer;
begin
  Result := '';
  i := 1;
  while i <= Length(aSQL) do
    if Copy(aSQL, i, 3) = '{s}' then
    begin
      Result := Result + Literal(aType, aSchema);
      Inc(i, 3);
    end
    else if Copy(aSQL, i, 3) = '{o}' then
    begin
      Result := Result + Literal(aType, aObject);
      Inc(i, 3);
    end
    else
    begin
      Result := Result + aSQL[i];
      Inc(i);
    end;
end;

{ ---------------------------------------------------------------- SQLite }

function SQLiteSQL(aKind: TCatalogKind; const aParent: String): String;
const
  USER_OBJECTS = 'from sqlite_master where name not like ''sqlite~_%'' escape ''~'' and type ';
begin
  Result := '';
  case aKind of
    ckRelation: Result := 'select name, '''', '''' ' + USER_OBJECTS + 'in (''table'', ''view'') order by name';
    ckTable: Result := 'select name, '''', '''' ' + USER_OBJECTS + '= ''table'' order by name';
    ckView: Result := 'select name, '''', '''' ' + USER_OBJECTS + '= ''view'' order by name';
    ckTrigger:
      begin
        Result := 'select name, tbl_name, '''' ' + USER_OBJECTS + '= ''trigger''';
        if aParent <> '' then Result := Result + ' and tbl_name = {o} collate nocase';
        Result := Result + ' order by name';
      end;
    ckColumn:
      Result := 'select name, trim(type || case when "notnull" <> 0 then '' NOT NULL'' else '''' end || ' +
        'case when dflt_value is not null then '' DEFAULT '' || dflt_value else '''' end || ' +
        'case when hidden in (2, 3) then '' GENERATED'' else '''' end), '''' ' +
        'from pragma_table_xinfo({o}) where hidden <> 1 order by cid';
    ckKey:
      Result := 'select ''PRIMARY KEY'', ''('' || group_concat(name, '', '') || '')'', '''' ' +
        'from (select name from pragma_table_info({o}) where pk > 0 order by pk) having count(*) > 0 ' +
        'union all select ''FOREIGN KEY'', ''('' || group_concat("from", '', '') || '') REFERENCES '' || "table" || ' +
        'coalesce('' ('' || group_concat("to", '', '') || '')'', '''') || '' ON UPDATE '' || on_update || ' +
        ''' ON DELETE '' || on_delete, '''' ' +
        'from (select * from pragma_foreign_key_list({o}) order by id, seq) group by id, "table", on_update, on_delete';
    ckIndex:
      Result := 'select l.name, case when l."unique" then ''UNIQUE '' else '''' end || ''('' || ' +
        '(select group_concat(coalesce(i.name, ''<expressão>''), '', '') from pragma_index_info(l.name) i) || '')'', ' +
        'coalesce(m.sql, '''') from pragma_index_list({o}) l ' +
        'left join sqlite_master m on m.type = ''index'' and m.name = l.name order by l.name';
  end;
end;

{ ------------------------------------------------------------ PostgreSQL }

function PostgresSQL(aKind: TCatalogKind; const aParent: String): String;
const
  CLASS_FROM = 'from pg_class c join pg_namespace n on n.oid = c.relnamespace ';
  THIS_CLASS = 'n.nspname = {s} and c.relname = {o}';

  function Relations(const aKinds: String): String;
  begin
    Result := 'select c.relname::text, '''', '''' ' + CLASS_FROM + 'where n.nspname = {s} and c.relkind in (' + aKinds +
      ') order by c.relname';
  end;

  { prokind surgiu na versão 11; pelo JSON a consulta serve também às anteriores. }
  function Routines(const aCondition, aDetail: String): String;
  begin
    Result := 'select p.proname::text, ''('' || pg_get_function_identity_arguments(p.oid) || '')''' + aDetail +
      ', p.oid::text from pg_proc p join pg_namespace n on n.oid = p.pronamespace ' +
      'where n.nspname = {s} and ' + aCondition + ' order by p.proname, 2';
  end;

begin
  Result := '';
  case aKind of
    ckSchema:
      Result := 'select nspname::text, '''', '''' from pg_namespace ' +
        'where nspname !~ ''^pg_'' and nspname <> ''information_schema'' order by nspname';
    ckRelation: Result := Relations('''r'', ''p'', ''f'', ''v'', ''m''');
    ckTable: Result := Relations('''r'', ''p'', ''f''');
    ckView: Result := Relations('''v''');
    ckMatView: Result := Relations('''m''');
    ckSequence: Result := Relations('''S''');
    ckTrigger:
      begin
        Result := 'select t.tgname::text, ' + IfThen(aParent = '', 'c.relname || '': '' || ', '') +
          'coalesce(substring(pg_get_triggerdef(t.oid, true) from '' ((?:BEFORE|AFTER|INSTEAD OF) .+?) ON ''), ''''), ' +
          't.oid::text from pg_trigger t join pg_class c on c.oid = t.tgrelid join pg_namespace n on n.oid = c.relnamespace ' +
          'where not t.tgisinternal and n.nspname = {s}';
        if aParent <> '' then Result := Result + ' and c.relname = {o}';
        Result := Result + ' order by t.tgname';
      end;
    ckProcedure: Result := Routines('to_jsonb(p) ->> ''prokind'' = ''p''', '');
    ckFunction:
      Result := Routines('coalesce(to_jsonb(p) ->> ''prokind'', case when (to_jsonb(p) ->> ''proisagg'')::boolean ' +
        'then ''a'' else ''f'' end) in (''f'', ''w'')', ' || '' : '' || coalesce(pg_get_function_result(p.oid), '''')');
    ckDatabase:
      Result := 'select datname::text, case when datname = current_database() then ''atual'' else '''' end, '''' ' +
        'from pg_database where not datistemplate order by datname';
    ckUser:
      Result := 'select rolname::text, concat_ws('', '', case when rolsuper then ''superusuário'' end, ' +
        'case when not rolcanlogin then ''sem login'' end), '''' from pg_roles where rolname !~ ''^pg_'' order by rolname';
    ckGrant:
      Result := 'select table_schema || ''.'' || table_name, string_agg(privilege_type::text, '', '' order by privilege_type::text), '''' ' +
        'from information_schema.role_table_grants where grantee = {o} ' +
        'and table_schema not in (''pg_catalog'', ''information_schema'') group by 1 order by 1';
    ckColumn:
      Result := 'select a.attname::text, format_type(a.atttypid, a.atttypmod) || ' +
        'case when to_jsonb(a) ->> ''attgenerated'' = ''s'' then '' GENERATED ALWAYS AS ('' || pg_get_expr(d.adbin, d.adrelid) || '') STORED'' ' +
        'when to_jsonb(a) ->> ''attgenerated'' = ''v'' then '' GENERATED ALWAYS AS ('' || pg_get_expr(d.adbin, d.adrelid) || '')'' ' +
        'when to_jsonb(a) ->> ''attidentity'' = ''a'' then '' GENERATED ALWAYS AS IDENTITY'' ' +
        'when to_jsonb(a) ->> ''attidentity'' = ''d'' then '' GENERATED BY DEFAULT AS IDENTITY'' ' +
        'when d.adbin is not null then '' DEFAULT '' || pg_get_expr(d.adbin, d.adrelid) else '''' end || ' +
        'case when a.attnotnull then '' NOT NULL'' else '''' end, '''' ' +
        'from pg_attribute a join pg_class c on c.oid = a.attrelid join pg_namespace n on n.oid = c.relnamespace ' +
        'left join pg_attrdef d on d.adrelid = a.attrelid and d.adnum = a.attnum ' +
        'where ' + THIS_CLASS + ' and a.attnum > 0 and not a.attisdropped order by a.attnum';
    ckKey, ckConstraint:
      Result := 'select k.conname::text, pg_get_constraintdef(k.oid), '''' from pg_constraint k ' +
        'join pg_class c on c.oid = k.conrelid join pg_namespace n on n.oid = c.relnamespace where ' + THIS_CLASS +
        ' and k.contype in (' + IfThen(aKind = ckKey, '''p'', ''u'', ''f'', ''x''', '''c''') + ') ' +
        'order by case k.contype when ''p'' then 1 when ''u'' then 2 else 3 end, k.conname';
    ckIndex:
      Result := 'select x.relname::text, case when i.indisunique then ''UNIQUE '' else '''' end || ' +
        'substring(pg_get_indexdef(i.indexrelid) from '' USING (.*)$''), ' +
        { O índice de uma chave é criado com ela. }
        'case when exists (select 1 from pg_constraint k where k.conindid = i.indexrelid and k.contype in (''p'', ''u'', ''x'')) ' +
        'then '''' else pg_get_indexdef(i.indexrelid) end ' +
        'from pg_index i join pg_class x on x.oid = i.indexrelid join pg_class c on c.oid = i.indrelid ' +
        'join pg_namespace n on n.oid = c.relnamespace where ' + THIS_CLASS + ' order by x.relname';
  end;
end;

{ -------------------------------------------------------- MySQL e MariaDB }

function MySQLSQL(aType: TDBType; aKind: TCatalogKind; const aParent: String): String;

  function Tables(const aCondition: String): String;
  begin
    Result := 'select table_name, '''', '''' from information_schema.tables where table_schema = {s} and ' + aCondition +
      ' order by table_name';
  end;

  function Routines(const aRoutine, aDetail: String): String;
  begin
    Result := 'select r.routine_name, concat(''('', coalesce((select group_concat(concat_ws('' '', p.parameter_mode, ' +
      'p.parameter_name, p.dtd_identifier) order by p.ordinal_position separator '', '') from information_schema.parameters p ' +
      'where p.specific_schema = r.routine_schema and p.specific_name = r.specific_name and p.routine_type = r.routine_type ' +
      'and p.ordinal_position > 0), ''''), '')''' + aDetail + '), '''' from information_schema.routines r ' +
      'where r.routine_schema = {s} and r.routine_type = ''' + aRoutine + ''' order by r.routine_name';
  end;

begin
  Result := '';
  case aKind of
    ckSchema:
      Result := 'select schema_name, '''', '''' from information_schema.schemata where schema_name not in ' +
        '(''information_schema'', ''performance_schema'', ''mysql'', ''sys'') order by schema_name';
    ckRelation: Result := Tables('table_type <> ''SEQUENCE''');
    ckTable: Result := Tables('table_type not in (''VIEW'', ''SYSTEM VIEW'', ''SEQUENCE'')');
    ckView: Result := Tables('table_type = ''VIEW''');
    ckSequence: Result := Tables('table_type = ''SEQUENCE''');
    ckTrigger:
      begin
        Result := 'select trigger_name, concat(' + IfThen(aParent = '', 'event_object_table, '': '', ', '') +
          'action_timing, '' '', event_manipulation), '''' from information_schema.triggers where trigger_schema = {s}';
        if aParent <> '' then Result := Result + ' and event_object_table = {o}';
        Result := Result + ' order by trigger_name';
      end;
    ckProcedure: Result := Routines('PROCEDURE', '');
    ckFunction: Result := Routines('FUNCTION', ', '' : '', r.dtd_identifier');
    ckUser:
      Result := 'select concat(user, ''@'', host), case when super_priv = ''Y'' then ''superusuário'' else '''' end, ' +
        '''''  from mysql.user order by 1';
    { O nome já vem como usuario@servidor; o servidor não contém "@". }
    ckGrant:
      Result := 'show grants for ' + Literal(aType, Copy(aParent, 1, RPos('@', aParent) - 1)) + '@' +
        Literal(aType, Copy(aParent, RPos('@', aParent) + 1, MaxInt));
    ckColumn:
      Result := 'select column_name, concat(column_type, if(is_nullable = ''NO'', '' NOT NULL'', ''''), ' +
        'if(column_default is null, '''', concat('' DEFAULT '', column_default)), if(extra = '''', '''', concat('' '', extra))), '''' ' +
        'from information_schema.columns where table_schema = {s} and table_name = {o} order by ordinal_position';
    ckKey:
      Result := 'select t.constraint_name, concat(t.constraint_type, '' ('', ' +
        'group_concat(k.column_name order by k.ordinal_position separator '', ''), '')'', ' +
        'coalesce(concat('' REFERENCES '', max(k.referenced_table_schema), ''.'', max(k.referenced_table_name), '' ('', ' +
        'group_concat(k.referenced_column_name order by k.ordinal_position separator '', ''), '') ON UPDATE '', ' +
        'max(r.update_rule), '' ON DELETE '', max(r.delete_rule)), '''')), '''' ' +
        'from information_schema.table_constraints t join information_schema.key_column_usage k ' +
        'on k.constraint_schema = t.constraint_schema and k.constraint_name = t.constraint_name ' +
        'and k.table_schema = t.table_schema and k.table_name = t.table_name ' +
        'left join information_schema.referential_constraints r on r.constraint_schema = t.constraint_schema ' +
        'and r.constraint_name = t.constraint_name and r.table_name = t.table_name ' +
        'where t.table_schema = {s} and t.table_name = {o} and t.constraint_type <> ''CHECK'' ' +
        'group by t.constraint_name, t.constraint_type ' +
        'order by case t.constraint_type when ''PRIMARY KEY'' then 1 when ''UNIQUE'' then 2 else 3 end, t.constraint_name';
    ckConstraint:
      Result := 'select t.constraint_name, concat(''CHECK '', c.check_clause), '''' from information_schema.table_constraints t ' +
        'join information_schema.check_constraints c on c.constraint_schema = t.constraint_schema ' +
        'and c.constraint_name = t.constraint_name ' +
        { No MariaDB o nome só é único dentro da tabela. }
        IfThen(aType = dbMariaDB, 'and c.table_name = t.table_name ', '') +
        'where t.table_schema = {s} and t.table_name = {o} and t.constraint_type = ''CHECK'' order by t.constraint_name';
    ckIndex:
      Result := 'select index_name, concat(if(max(non_unique) = 0, ''UNIQUE '', ''''), max(index_type), '' ('', ' +
        'group_concat(coalesce(column_name, ''<expressão>'') order by seq_in_index separator '', ''), '')''), '''' ' +
        'from information_schema.statistics where table_schema = {s} and table_name = {o} ' +
        'group by index_name order by index_name';
  end;
end;

{ -------------------------------------------------------------- Firebird }

const
  { Tipo de um registro "f" de RDB$FIELDS. }
  FIREBIRD_TYPE =
    'case when f.rdb$field_type in (7, 8, 16, 26) and (coalesce(f.rdb$field_sub_type, 0) in (1, 2) or f.rdb$field_scale < 0) ' +
    'then case when f.rdb$field_sub_type = 2 then ''DECIMAL('' else ''NUMERIC('' end || ' +
    'coalesce(nullif(f.rdb$field_precision, 0), case f.rdb$field_type when 7 then 4 when 8 then 9 when 16 then 18 else 38 end) || '', '' || ' +
    '(-f.rdb$field_scale) || '')'' ' +
    'else case f.rdb$field_type when 7 then ''SMALLINT'' when 8 then ''INTEGER'' when 10 then ''FLOAT'' when 12 then ''DATE'' ' +
    'when 13 then ''TIME'' when 14 then ''CHAR('' || coalesce(f.rdb$character_length, f.rdb$field_length) || '')'' ' +
    'when 16 then ''BIGINT'' when 23 then ''BOOLEAN'' when 24 then ''DECFLOAT(16)'' when 25 then ''DECFLOAT(34)'' ' +
    'when 26 then ''INT128'' when 27 then ''DOUBLE PRECISION'' when 28 then ''TIME WITH TIME ZONE'' ' +
    'when 29 then ''TIMESTAMP WITH TIME ZONE'' when 35 then ''TIMESTAMP'' ' +
    'when 37 then ''VARCHAR('' || coalesce(f.rdb$character_length, f.rdb$field_length) || '')'' ' +
    'when 261 then ''BLOB SUB_TYPE '' || coalesce(f.rdb$field_sub_type, 0) else ''TIPO '' || f.rdb$field_type end end';

  FIREBIRD_TRIGGER_TYPE =
    'case t.rdb$trigger_type when 1 then ''BEFORE INSERT'' when 2 then ''AFTER INSERT'' when 3 then ''BEFORE UPDATE'' ' +
    'when 4 then ''AFTER UPDATE'' when 5 then ''BEFORE DELETE'' when 6 then ''AFTER DELETE'' ' +
    'when 17 then ''BEFORE INSERT OR UPDATE'' when 18 then ''AFTER INSERT OR UPDATE'' ' +
    'when 25 then ''BEFORE INSERT OR DELETE'' when 26 then ''AFTER INSERT OR DELETE'' ' +
    'when 27 then ''BEFORE UPDATE OR DELETE'' when 28 then ''AFTER UPDATE OR DELETE'' ' +
    'when 113 then ''BEFORE INSERT OR UPDATE OR DELETE'' when 114 then ''AFTER INSERT OR UPDATE OR DELETE'' ' +
    'when 8192 then ''ON CONNECT'' when 8193 then ''ON DISCONNECT'' when 8194 then ''ON TRANSACTION START'' ' +
    'when 8195 then ''ON TRANSACTION COMMIT'' when 8196 then ''ON TRANSACTION ROLLBACK'' else ''DDL'' end';

  { Os nomes são CHAR com espaços à direita, assim como um CASE entre textos de
    tamanhos diferentes; por isso os trim. }
  FIREBIRD_SEGMENTS = '(select list(''"'' || trim(trailing from s.rdb$field_name) || ''"'', '', '') from ' +
    '(select rdb$field_name from rdb$index_segments where rdb$index_name = %s order by rdb$field_position) s)';

function FirebirdSQL(aKind: TCatalogKind; const aParent: String): String;

  function Named(const aTable, aColumn, aCondition: String): String;
  begin
    Result := 'select trim(trailing from ' + aColumn + '), '''', '''' from ' + aTable +
      ' where coalesce(rdb$system_flag, 0) = 0' + aCondition + ' order by 1';
  end;

begin
  Result := '';
  case aKind of
    ckRelation: Result := Named('rdb$relations', 'rdb$relation_name', '');
    ckTable: Result := Named('rdb$relations', 'rdb$relation_name', ' and rdb$view_blr is null');
    ckView: Result := Named('rdb$relations', 'rdb$relation_name', ' and rdb$view_blr is not null');
    ckSequence: Result := Named('rdb$generators', 'rdb$generator_name', '');
    ckProcedure: Result := Named('rdb$procedures', 'rdb$procedure_name', ' and rdb$package_name is null');
    ckFunction: Result := Named('rdb$functions', 'rdb$function_name', ' and rdb$package_name is null');
    ckPackage: Result := Named('rdb$packages', 'rdb$package_name', '');
    ckTrigger:
      begin
        Result := 'select trim(trailing from t.rdb$trigger_name), ' +
          IfThen(aParent = '', 'coalesce(trim(trailing from t.rdb$relation_name) || '': '', '''') || ', '') +
          FIREBIRD_TRIGGER_TYPE + ' || trim(trailing from case when t.rdb$trigger_inactive = 1 then '' (inativo)'' else '''' end), '''' ' +
          'from rdb$triggers t where coalesce(t.rdb$system_flag, 0) = 0';
        if aParent <> '' then Result := Result + ' and t.rdb$relation_name = {o}';
        Result := Result + ' order by 1';
      end;
    ckUser:
      Result := 'select trim(trailing from sec$user_name), case when sec$admin then ''administrador'' else '''' end, '''' ' +
        'from sec$users order by 1';
    ckGrant:
      Result := 'select trim(trailing from p.rdb$relation_name), list(distinct case trim(p.rdb$privilege) when ''S'' then ''SELECT'' ' +
        'when ''I'' then ''INSERT'' when ''U'' then ''UPDATE'' when ''D'' then ''DELETE'' when ''R'' then ''REFERENCES'' ' +
        'when ''X'' then ''EXECUTE'' when ''G'' then ''USAGE'' when ''M'' then ''MEMBER'' else trim(p.rdb$privilege) end, '', ''), '''' ' +
        'from rdb$user_privileges p where p.rdb$user = {o} and p.rdb$relation_name not starting with ''RDB$'' ' +
        'and p.rdb$relation_name not starting with ''SEC$'' and p.rdb$relation_name not starting with ''MON$'' ' +
        'and p.rdb$relation_name not starting with ''SQL$'' group by 1 order by 1';
    ckColumn:
      Result := 'select trim(trailing from r.rdb$field_name), ' +
        'case when f.rdb$computed_source is not null then ''COMPUTED BY '' || f.rdb$computed_source else ' +
        { Domínio definido pelo usuário, com o tipo ao lado. }
        'case when f.rdb$field_name starting with ''RDB$'' then ' + FIREBIRD_TYPE +
        ' else ''"'' || trim(trailing from f.rdb$field_name) || ''" /* '' || ' + FIREBIRD_TYPE + ' || '' */'' end || ' +
        'case r.rdb$identity_type when 0 then '' GENERATED ALWAYS AS IDENTITY'' when 1 then '' GENERATED BY DEFAULT AS IDENTITY'' else '''' end || ' +
        'coalesce('' '' || r.rdb$default_source, '''') || trim(trailing from case when r.rdb$null_flag = 1 then '' NOT NULL'' else '''' end) end, '''' ' +
        'from rdb$relation_fields r join rdb$fields f on f.rdb$field_name = r.rdb$field_source ' +
        'where r.rdb$relation_name = {o} order by r.rdb$field_position';
    ckKey:
      Result := 'select trim(trailing from c.rdb$constraint_name), trim(trailing from c.rdb$constraint_type) || '' ('' || ' +
        Format(FIREBIRD_SEGMENTS, ['c.rdb$index_name']) + ' || '')'' || ' +
        'coalesce('' REFERENCES "'' || trim(trailing from o.rdb$relation_name) || ''" ('' || ' +
        Format(FIREBIRD_SEGMENTS, ['o.rdb$index_name']) + ' || '')'' || ' +
        'case when trim(r.rdb$update_rule) = ''RESTRICT'' then '''' else '' ON UPDATE '' || trim(r.rdb$update_rule) end || ' +
        'case when trim(r.rdb$delete_rule) = ''RESTRICT'' then '''' else '' ON DELETE '' || trim(r.rdb$delete_rule) end, ''''), '''' ' +
        'from rdb$relation_constraints c left join rdb$ref_constraints r on r.rdb$constraint_name = c.rdb$constraint_name ' +
        'left join rdb$relation_constraints o on o.rdb$constraint_name = r.rdb$const_name_uq ' +
        'where c.rdb$relation_name = {o} and c.rdb$constraint_type in (''PRIMARY KEY'', ''UNIQUE'', ''FOREIGN KEY'') ' +
        'order by case c.rdb$constraint_type when ''PRIMARY KEY'' then 1 when ''UNIQUE'' then 2 else 3 end, 1';
    ckConstraint:
      Result := 'select trim(trailing from c.rdb$constraint_name), t.rdb$trigger_source, '''' from rdb$relation_constraints c ' +
        'join rdb$check_constraints k on k.rdb$constraint_name = c.rdb$constraint_name ' +
        'join rdb$triggers t on t.rdb$trigger_name = k.rdb$trigger_name and t.rdb$trigger_type = 1 ' +
        'where c.rdb$relation_name = {o} and c.rdb$constraint_type = ''CHECK'' order by 1';
    ckIndex:
      Result := 'select trim(trailing from i.rdb$index_name), trim('''' || trim(trailing from case when i.rdb$unique_flag = 1 then ''UNIQUE'' else '''' end) || ' +
        'trim(trailing from case when i.rdb$index_type = 1 then '' DESCENDING'' else '''' end)) || '' '' || ' +
        'coalesce(i.rdb$expression_source, ''('' || ' + Format(FIREBIRD_SEGMENTS, ['i.rdb$index_name']) + ' || '')''), ' +
        'case when exists (select 1 from rdb$relation_constraints c where c.rdb$index_name = i.rdb$index_name) then '''' else ' +
        '''CREATE'' || trim(trailing from case when i.rdb$unique_flag = 1 then '' UNIQUE'' else '''' end) || ' +
        'trim(trailing from case when i.rdb$index_type = 1 then '' DESCENDING'' else '''' end) || '' INDEX "'' || trim(trailing from i.rdb$index_name) || ' +
        '''" ON "'' || trim(trailing from i.rdb$relation_name) || ''" '' || ' +
        'coalesce(''COMPUTED BY '' || i.rdb$expression_source, ''('' || ' + Format(FIREBIRD_SEGMENTS, ['i.rdb$index_name']) +
        ' || '')'') end from rdb$indices i where i.rdb$relation_name = {o} order by 1';
  end;
end;

{ ------------------------------------------------------------ SQL Server }

const
  MSSQL_TYPE =
    'case when t.is_user_defined = 1 then quotename(schema_name(t.schema_id)) + ''.'' + quotename(t.name) else t.name end + ' +
    'case when t.is_user_defined = 1 then '''' ' +
    'when t.name in (''varchar'', ''char'', ''varbinary'', ''binary'') then ''('' + case when c.max_length = -1 then ''max'' ' +
    'else cast(c.max_length as varchar(10)) end + '')'' ' +
    'when t.name in (''nvarchar'', ''nchar'') then ''('' + case when c.max_length = -1 then ''max'' ' +
    'else cast(c.max_length / 2 as varchar(10)) end + '')'' ' +
    'when t.name in (''decimal'', ''numeric'') then ''('' + cast(c.precision as varchar(10)) + '', '' + cast(c.scale as varchar(10)) + '')'' ' +
    'when t.name in (''datetime2'', ''datetimeoffset'', ''time'') then ''('' + cast(c.scale as varchar(10)) + '')'' else '''' end';

{ Lista de colunas separada por vírgulas, sem depender de STRING_AGG (2017). }
function MSSQLList(const aExpression, aFrom, aOrder: String): String;
begin
  Result := 'stuff((select '', '' + ' + aExpression + ' ' + aFrom + ' order by ' + aOrder +
    ' for xml path(''''), type).value(''.'', ''nvarchar(max)''), 1, 2, '''')';
end;

function MSSQLSQL(aKind: TCatalogKind; const aParent: String): String;
const
  THIS_OBJECT = 'object_id(quotename({s}) + ''.'' + quotename({o}))';

  function Objects(const aTypes: String): String;
  begin
    Result := 'select o.name, '''', '''' from sys.objects o where schema_name(o.schema_id) = {s} and o.is_ms_shipped = 0 ' +
      'and o.type in (' + aTypes + ') order by o.name';
  end;

var
  Columns, References, IndexColumns: String;
begin
  Result := '';
  Columns := MSSQLList('quotename(c.name) + case when x.is_descending_key = 1 then '' DESC'' else '''' end',
    'from sys.index_columns x join sys.columns c on c.object_id = x.object_id and c.column_id = x.column_id ' +
    'where x.object_id = i.object_id and x.index_id = i.index_id and x.is_included_column = 0', 'x.key_ordinal');
  case aKind of
    ckSchema:
      Result := 'select name, '''', '''' from sys.schemas where schema_id < 16384 ' +
        'and name not in (''sys'', ''INFORMATION_SCHEMA'', ''guest'') order by name';
    ckRelation: Result := Objects('''U'', ''V''');
    ckTable: Result := Objects('''U''');
    ckView: Result := Objects('''V''');
    ckSequence: Result := Objects('''SO''');
    ckProcedure: Result := Objects('''P'', ''PC''');
    ckFunction: Result := Objects('''FN'', ''IF'', ''TF'', ''FS'', ''FT''');
    ckSynonym:
      Result := 'select name, base_object_name, '''' from sys.synonyms where schema_name(schema_id) = {s} order by name';
    ckTrigger:
      begin
        Result := 'select t.name, ' + IfThen(aParent = '', 'o.name + '': '' + ', '') +
          'case when t.is_instead_of_trigger = 1 then ''INSTEAD OF '' else ''AFTER '' end + ' +
          MSSQLList('e.type_desc', 'from sys.trigger_events e where e.object_id = t.object_id', 'e.type') + ', '''' ' +
          'from sys.triggers t join sys.objects o on o.object_id = t.parent_id where schema_name(o.schema_id) = {s}';
        if aParent <> '' then Result := Result + ' and o.name = {o}';
        Result := Result + ' order by t.name';
      end;
    ckDatabase:
      Result := 'select name, case when name = db_name() then ''atual'' else '''' end, '''' from sys.databases order by name';
    ckUser:
      Result := 'select name, type_desc, '''' from sys.database_principals where type in (''S'', ''U'', ''G'', ''R'') ' +
        'and is_fixed_role = 0 and name not in (''sys'', ''INFORMATION_SCHEMA'') order by name';
    ckGrant:
      Result := 'select coalesce(object_schema_name(p.major_id) + ''.'' + object_name(p.major_id), p.class_desc), ' +
        'p.state_desc + '' '' + p.permission_name, '''' from sys.database_permissions p ' +
        'where p.grantee_principal_id = user_id({o}) order by 1, 2';
    ckColumn:
      Result := 'select c.name, case when k.definition is not null then ''AS '' + k.definition else ' + MSSQL_TYPE + ' + ' +
        'case when i.column_id is not null then '' IDENTITY('' + cast(i.seed_value as varchar(40)) + '', '' + ' +
        'cast(i.increment_value as varchar(40)) + '')'' else '''' end + ' +
        'case when d.definition is not null then '' DEFAULT '' + d.definition else '''' end + ' +
        'case when c.is_nullable = 0 then '' NOT NULL'' else '' NULL'' end end, '''' ' +
        'from sys.columns c join sys.types t on t.user_type_id = c.user_type_id ' +
        'left join sys.computed_columns k on k.object_id = c.object_id and k.column_id = c.column_id ' +
        'left join sys.identity_columns i on i.object_id = c.object_id and i.column_id = c.column_id ' +
        'left join sys.default_constraints d on d.object_id = c.default_object_id ' +
        'where c.object_id = ' + THIS_OBJECT + ' order by c.column_id';
    ckKey:
      begin
        IndexColumns := MSSQLList('quotename(col_name(x.parent_object_id, x.parent_column_id))',
          'from sys.foreign_key_columns x where x.constraint_object_id = f.object_id', 'x.constraint_column_id');
        References := MSSQLList('quotename(col_name(x.referenced_object_id, x.referenced_column_id))',
          'from sys.foreign_key_columns x where x.constraint_object_id = f.object_id', 'x.constraint_column_id');
        Result := 'select i.name, case when i.is_primary_key = 1 then ''PRIMARY KEY '' else ''UNIQUE '' end + ' +
          'i.type_desc collate database_default + '' ('' + ' + Columns + ' + '')'', '''' from sys.indexes i ' +
          'where i.object_id = ' + THIS_OBJECT + ' and (i.is_primary_key = 1 or i.is_unique_constraint = 1) ' +
          'union all select f.name, ''FOREIGN KEY ('' + ' + IndexColumns + ' + '') REFERENCES '' + ' +
          'quotename(object_schema_name(f.referenced_object_id)) + ''.'' + quotename(object_name(f.referenced_object_id)) + ' +
          ''' ('' + ' + References + ' + '') ON UPDATE '' + replace(f.update_referential_action_desc collate database_default, ''_'', '' '') + ' +
          ''' ON DELETE '' + replace(f.delete_referential_action_desc collate database_default, ''_'', '' ''), '''' ' +
          'from sys.foreign_keys f where f.parent_object_id = ' + THIS_OBJECT;
      end;
    ckConstraint:
      Result := 'select name, ''CHECK '' + coalesce(definition, ''(sem permissão para ver)''), '''' from sys.check_constraints where parent_object_id = ' +
        THIS_OBJECT + ' order by name';
    ckIndex:
      Result := 'select i.name, case when i.is_unique = 1 then ''UNIQUE '' else '''' end + i.type_desc collate database_default + ' +
        ''' ('' + coalesce(' + Columns + ', '''') + '')'', case when i.is_primary_key = 1 or i.is_unique_constraint = 1 ' +
        'or i.type not in (1, 2) then '''' else ' +
        '''CREATE '' + case when i.is_unique = 1 then ''UNIQUE '' else '''' end + i.type_desc collate database_default + ' +
        ''' INDEX '' + quotename(i.name) + '' ON '' + quotename({s}) + ''.'' + quotename({o}) + '' ('' + ' + Columns + ' + '')'' + ' +
        'coalesce('' INCLUDE ('' + ' + MSSQLList('quotename(c.name)',
        'from sys.index_columns x join sys.columns c on c.object_id = x.object_id and c.column_id = x.column_id ' +
        'where x.object_id = i.object_id and x.index_id = i.index_id and x.is_included_column = 1', 'x.index_column_id') +
        ' + '')'', '''') + coalesce('' WHERE '' + i.filter_definition, '''') end ' +
        'from sys.indexes i where i.object_id = ' + THIS_OBJECT + ' and i.name is not null order by i.name';
  end;
end;

{ ---------------------------------------------------------------- Oracle }

function OracleSQL(aKind: TCatalogKind; const aParent: String): String;

  function Objects(const aTypes: String): String;
  begin
    Result := 'select object_name, case status when ''INVALID'' then ''inválido'' end, '''' from all_objects ' +
      'where owner = {s} and object_type in (' + aTypes + ') order by object_name';
  end;

begin
  Result := '';
  case aKind of
    ckSchema: Result := 'select username, '''', '''' from all_users order by username';
    ckRelation: Result := Objects('''TABLE'', ''VIEW''');
    { Uma view materializada também aparece como tabela. }
    ckTable:
      Result := 'select t.table_name, '''', '''' from all_tables t where t.owner = {s} and not exists (select 1 from all_mviews m ' +
        'where m.owner = t.owner and m.mview_name = t.table_name) order by t.table_name';
    ckView: Result := Objects('''VIEW''');
    ckMatView: Result := 'select mview_name, '''', '''' from all_mviews where owner = {s} order by mview_name';
    ckSequence: Result := Objects('''SEQUENCE''');
    ckProcedure: Result := Objects('''PROCEDURE''');
    ckFunction: Result := Objects('''FUNCTION''');
    ckPackage: Result := Objects('''PACKAGE''');
    ckSynonym:
      Result := 'select synonym_name, nvl2(table_owner, table_owner || ''.'', '''') || table_name, '''' from all_synonyms ' +
        'where owner = {s} order by synonym_name';
    ckTrigger:
      begin
        Result := 'select trigger_name, ' + IfThen(aParent = '', 'table_name || '': '' || ', '') +
          'trigger_type || '' '' || triggering_event, '''' from all_triggers where ';
        if aParent = '' then
          Result := Result + 'owner = {s}'
        else
          Result := Result + 'table_owner = {s} and table_name = {o}';
        Result := Result + ' order by trigger_name';
      end;
    ckUser: Result := 'select username, '''', '''' from all_users order by username';
    ckGrant:
      Result := 'select table_schema || ''.'' || table_name, listagg(privilege, '', '') within group (order by privilege), '''' ' +
        'from all_tab_privs where grantee = {o} group by table_schema, table_name order by 1';
    ckColumn:
      { O valor padrão é do tipo LONG e não pode ser usado em expressões. }
      Result := 'select column_name, data_type || case when data_type in (''CHAR'', ''VARCHAR2'', ''NCHAR'', ''NVARCHAR2'') ' +
        'then ''('' || char_length || '')'' when data_type = ''RAW'' then ''('' || data_length || '')'' ' +
        'when data_type = ''NUMBER'' and data_precision is not null then ''('' || data_precision || '', '' || nvl(data_scale, 0) || '')'' ' +
        'end || case nullable when ''N'' then '' NOT NULL'' end, '''' from all_tab_columns ' +
        'where owner = {s} and table_name = {o} order by column_id';
    ckKey:
      Result := 'select c.constraint_name, case c.constraint_type when ''P'' then ''PRIMARY KEY'' when ''U'' then ''UNIQUE'' ' +
        'else ''FOREIGN KEY'' end || '' ('' || (select listagg(k.column_name, '', '') within group (order by k.position) ' +
        'from all_cons_columns k where k.owner = c.owner and k.constraint_name = c.constraint_name) || '')'' || ' +
        'case c.constraint_type when ''R'' then (select '' REFERENCES '' || max(k.owner || ''.'' || k.table_name) || '' ('' || ' +
        'listagg(k.column_name, '', '') within group (order by k.position) || '')'' from all_cons_columns k ' +
        'where k.owner = c.r_owner and k.constraint_name = c.r_constraint_name) || '' ON DELETE '' || c.delete_rule end, '''' ' +
        'from all_constraints c where c.owner = {s} and c.table_name = {o} and c.constraint_type in (''P'', ''U'', ''R'') ' +
        'order by case c.constraint_type when ''P'' then 1 when ''U'' then 2 else 3 end, c.constraint_name';
    ckConstraint:
      Result := 'select constraint_name, ''CHECK ('' || search_condition_vc || '')'', '''' from all_constraints ' +
        'where owner = {s} and table_name = {o} and constraint_type = ''C'' order by constraint_name';
    ckIndex:
      Result := 'select i.index_name, case i.uniqueness when ''UNIQUE'' then ''UNIQUE '' end || i.index_type || '' ('' || ' +
        '(select listagg(k.column_name, '', '') within group (order by k.column_position) from all_ind_columns k ' +
        'where k.index_owner = i.owner and k.index_name = i.index_name) || '')'', '''' from all_indexes i ' +
        'where i.table_owner = {s} and i.table_name = {o} order by i.index_name';
  end;
end;

function CatalogSQL(aType: TDBType; aKind: TCatalogKind; const aSchema, aParent: String): String;
begin
  case aType of
    dbSQLite3: Result := SQLiteSQL(aKind, aParent);
    dbPostgres: Result := PostgresSQL(aKind, aParent);
    dbMySQL, dbMariaDB: Result := MySQLSQL(aType, aKind, aParent);
    dbFirebird: Result := FirebirdSQL(aKind, aParent);
    dbMSSQL: Result := MSSQLSQL(aKind, aParent);
    dbOracle: Result := OracleSQL(aKind, aParent);
    else Result := '';
  end;
  { O nome de usuário do MySQL já foi incluído e pode conter chaves. }
  if (aType in [dbMySQL, dbMariaDB]) and (aKind = ckGrant) then Exit;
  Result := Fill(aType, Result, aSchema, aParent);
end;

{ --------------------------------------------------------------- Leitura }

{ Para bancos sem catálogo conhecido: só os nomes e os tipos do driver. }
procedure LoadFromDriver(aSession: TDBSession; aKind: TCatalogKind; const aParent: String; aList: TObjectList);
var
  Names: TStringList;
  Item: TCatalogItem;
  Rows: TExecResult;
  i: Integer;
begin
  if aKind = ckColumn then
  begin
    Rows := RunStatement(aSession, 'SELECT * FROM ' + QuoteIdentifier(aSession.DBType, aParent) + ' WHERE 1=0');
    try
      for i := 0 to Rows.Data.FieldCount - 1 do
      begin
        Item := TCatalogItem.Create(aKind, '', aParent, Rows.Data.Fields[i].FieldName);
        Item.Detail := FriendlyFieldTypeName(Rows.Data.Fields[i].DataType);
        aList.Add(Item);
      end;
    finally
      Rows.Free;
    end;
    Exit;
  end;
  if not (aKind in [ckRelation, ckTable]) then Exit;
  Names := TStringList.Create;
  try
    aSession.Connection.GetTableNames(Names, False);
    Names.Sort;
    for i := 0 to Names.Count - 1 do
      aList.Add(TCatalogItem.Create(aKind, '', '', Names[i]));
  finally
    Names.Free;
  end;
end;

function LoadCatalog(aSession: TDBSession; aKind: TCatalogKind; const aSchema, aParent: String): TObjectList;
var
  SQL: String;
  Rows: TExecResult;
  Item: TCatalogItem;
begin
  Result := TObjectList.Create(True);
  try
    SQL := CatalogSQL(aSession.DBType, aKind, aSchema, aParent);
    if SQL = '' then
    begin
      LoadFromDriver(aSession, aKind, aParent, Result);
      Exit;
    end;
    Rows := RunStatement(aSession, SQL);
    try
      while not Rows.Data.EOF do
      begin
        Item := TCatalogItem.Create(aKind, aSchema, aParent, Rows.Data.Fields[0].AsString);
        { SHOW GRANTS devolve uma coluna só. }
        if Rows.Data.FieldCount > 2 then
        begin
          Item.Detail := Trim(Rows.Data.Fields[1].AsString);
          Item.Id := Trim(Rows.Data.Fields[2].AsString);
        end;
        Result.Add(Item);
        Rows.Data.Next;
      end;
    finally
      Rows.Free;
    end;
  except
    Result.Free;
    raise;
  end;
end;

function LoadDriverRelations(aSession: TDBSession): TObjectList;
begin
  Result := TObjectList.Create(True);
  try
    LoadFromDriver(aSession, ckRelation, '', Result);
  except
    Result.Free;
    raise;
  end;
end;

{ Primeira coluna de todas as linhas, uma por linha. }
function ReadText(aSession: TDBSession; const aSQL: String; aColumn: Integer = 0): String;
var
  Rows: TExecResult;
begin
  Result := '';
  Rows := RunStatement(aSession, aSQL);
  try
    while not Rows.Data.EOF do
    begin
      if Result <> '' then Result := Result + LineEnding;
      Result := Result + Rows.Data.Fields[aColumn].AsString;
      Rows.Data.Next;
    end;
  finally
    Rows.Free;
  end;
end;

function LoadDefaultSchema(aSession: TDBSession): String;
begin
  case aSession.DBType of
    dbPostgres: Result := ReadText(aSession, 'select current_schema()::text');
    dbMySQL, dbMariaDB: Result := ReadText(aSession, 'select database()');
    dbMSSQL: Result := ReadText(aSession, 'select schema_name()');
    dbOracle: Result := ReadText(aSession, 'select sys_context(''USERENV'', ''CURRENT_SCHEMA'') from dual');
    else Result := '';
  end;
end;

{ ------------------------------------------------------------------ DDL }

{ CREATE TABLE montado com o que a árvore mostra. aSuffix vai após o parêntese. }
function BuildTable(aSession: TDBSession; aItem: TCatalogItem; const aSuffix: String): String;
const
  PARTS: array[0..2] of TCatalogKind = (ckColumn, ckKey, ckConstraint);
var
  Items: TObjectList;
  Part: TCatalogItem;
  Body, Indexes, Target: String;
  i, j: Integer;
begin
  Body := '';
  Indexes := '';
  Target := QualifiedName(aSession.DBType, aItem.Schema, aItem.Name, '');
  for i := Low(PARTS) to High(PARTS) do
  begin
    Items := LoadCatalog(aSession, PARTS[i], aItem.Schema, aItem.Name);
    try
      for j := 0 to Items.Count - 1 do
      begin
        Part := TCatalogItem(Items[j]);
        if Body <> '' then Body := Body + ',' + LineEnding;
        Body := Body + '  ';
        { Nomes gerados pelo Firebird não podem ser usados em um CREATE. }
        if (PARTS[i] <> ckColumn) and not ((aSession.DBType = dbFirebird) and StartsStr('INTEG_', Part.Name)) then
          Body := Body + 'CONSTRAINT ';
        if (PARTS[i] = ckColumn) or not ((aSession.DBType = dbFirebird) and StartsStr('INTEG_', Part.Name)) then
          Body := Body + QuoteIdentifier(aSession.DBType, Part.Name) + ' ';
        Body := Body + Part.Detail;
      end;
      if (PARTS[i] = ckColumn) and (Items.Count = 0) then
        raise Exception.Create('A tabela não foi encontrada ou não tem colunas visíveis para este usuário.');
    finally
      Items.Free;
    end;
  end;
  Items := LoadCatalog(aSession, ckIndex, aItem.Schema, aItem.Name);
  try
    for j := 0 to Items.Count - 1 do
      if TCatalogItem(Items[j]).Id <> '' then
        Indexes := Indexes + LineEnding + LineEnding + TCatalogItem(Items[j]).Id + ';';
  finally
    Items.Free;
  end;
  Result := 'CREATE TABLE ' + Target + ' (' + LineEnding + Body + LineEnding + ')' + aSuffix + ';' + Indexes;
end;

function PostgresDDL(aSession: TDBSession; aItem: TCatalogItem): String;
var
  Target: String;

  function Read(const aSQL: String): String;
  begin
    Result := ReadText(aSession, Fill(dbPostgres, aSQL, aItem.Schema, aItem.Name));
  end;

const
  THIS_CLASS = ' from pg_class c join pg_namespace n on n.oid = c.relnamespace where n.nspname = {s} and c.relname = {o}';
var
  Extra: String;
begin
  Target := QualifiedName(dbPostgres, aItem.Schema, aItem.Name, '');
  case aItem.Kind of
    ckTable:
      begin
        Extra := Read('select '' SERVER '' || quote_ident(s.srvname) || coalesce('' OPTIONS ('' || (select string_agg(' +
          'quote_ident(o.option_name) || '' '' || quote_literal(o.option_value), '', '') from pg_options_to_table(t.ftoptions) o) || '')'', '''') ' +
          'from pg_foreign_table t join pg_foreign_server s on s.oid = t.ftserver join pg_class c on c.oid = t.ftrelid ' +
          'join pg_namespace n on n.oid = c.relnamespace where n.nspname = {s} and c.relname = {o}');
        if Extra <> '' then
          Exit(StringReplace(BuildTable(aSession, aItem, Extra), 'CREATE TABLE', 'CREATE FOREIGN TABLE', []));
        Result := BuildTable(aSession, aItem, Read('select coalesce('' PARTITION BY '' || pg_get_partkeydef(c.oid), '''')' + THIS_CLASS));
        Extra := Read('select ''ALTER TABLE '' || (select format(''%I.%I'', pn.nspname, p.relname) from pg_class p ' +
          'join pg_namespace pn on pn.oid = p.relnamespace where p.oid = i.inhparent) || ' +
          ''' ATTACH PARTITION '' || format(''%I.%I'', n.nspname, c.relname) || '' '' || ' +
          'pg_get_expr(c.relpartbound, c.oid) || '';'' from pg_class c join pg_namespace n on n.oid = c.relnamespace ' +
          'join pg_inherits i on i.inhrelid = c.oid where n.nspname = {s} and c.relname = {o} and c.relispartition');
        if Extra <> '' then Result := Result + LineEnding + LineEnding + Extra;
      end;
    ckView: Result := 'CREATE OR REPLACE VIEW ' + Target + ' AS' + LineEnding + Read('select pg_get_viewdef(c.oid, true)' + THIS_CLASS);
    ckMatView:
      begin
        Result := 'CREATE MATERIALIZED VIEW ' + Target + ' AS' + LineEnding + Read('select pg_get_viewdef(c.oid, true)' + THIS_CLASS);
        Extra := Read('select pg_get_indexdef(i.indexrelid) || '';'' from pg_index i join pg_class c on c.oid = i.indrelid ' +
          'join pg_namespace n on n.oid = c.relnamespace where n.nspname = {s} and c.relname = {o} order by 1');
        if Extra <> '' then Result := Result + LineEnding + LineEnding + Extra;
      end;
    ckSequence:
      Result := 'CREATE SEQUENCE ' + Target + Read('select '' AS '' || data_type || '' INCREMENT BY '' || increment_by || ' +
        ''' MINVALUE '' || min_value || '' MAXVALUE '' || max_value || '' START WITH '' || start_value || '' CACHE '' || cache_size || ' +
        'case when cycle then '' CYCLE'' else '''' end from pg_sequences where schemaname = {s} and sequencename = {o}') + ';';
    ckTrigger: Result := ReadText(aSession, 'select pg_get_triggerdef(' + IntToStr(StrToInt64(aItem.Id)) + ')') + ';';
    ckProcedure, ckFunction:
      Result := TrimRight(ReadText(aSession, 'select pg_get_functiondef(' + IntToStr(StrToInt64(aItem.Id)) + ')')) + ';';
    else Result := '';
  end;
end;

function MySQLDDL(aSession: TDBSession; aItem: TCatalogItem): String;
var
  Target: String;
begin
  Target := QualifiedName(aSession.DBType, aItem.Schema, aItem.Name, '');
  case aItem.Kind of
    ckTable: Result := ReadText(aSession, 'show create table ' + Target, 1) + ';';
    ckView: Result := ReadText(aSession, 'show create view ' + Target, 1) + ';';
    ckSequence: Result := ReadText(aSession, 'show create sequence ' + Target, 1) + ';';
    else
    begin
      case aItem.Kind of
        ckTrigger: Result := 'trigger ';
        ckFunction: Result := 'function ';
        else Result := 'procedure ';
      end;
      Result := ReadText(aSession, 'show create ' + Result + Target, 2);
      if Result = '' then
        raise Exception.Create('O usuário da conexão não tem permissão para ver esta definição.');
      Result := 'DELIMITER //' + LineEnding + Result + '//' + LineEnding + 'DELIMITER ;';
    end;
  end;
end;

function FirebirdDDL(aSession: TDBSession; aItem: TCatalogItem): String;
var
  Target, Inputs, Outputs: String;

  function Read(const aSQL: String): String;
  begin
    Result := ReadText(aSession, Fill(dbFirebird, aSQL, '', aItem.Name));
  end;

  function Term(const aText: String): String;
  begin
    Result := 'SET TERM ^ ;' + LineEnding + LineEnding + TrimRight(aText) + '^' + LineEnding + LineEnding + 'SET TERM ; ^';
  end;

  { Rotinas externas ou com o código removido não podem ser recriadas. }
  function Source(const aSQL: String): String;
  begin
    Result := Read(aSQL);
    if Trim(Result) = '' then
      raise Exception.Create('O código-fonte deste objeto não está gravado no banco.');
  end;

  { Os parâmetros vêm um por linha. }
  function Commas(const aText: String): String;
  begin
    Result := StringReplace(aText, LineEnding, ',' + LineEnding + '  ', [rfReplaceAll]);
  end;

  function Parameters(aType: Integer): String;
  begin
    Result := Commas(Read('select ''"'' || trim(trailing from p.rdb$parameter_name) || ''" '' || ' + FIREBIRD_TYPE +
      ' || trim(trailing from case when p.rdb$null_flag = 1 then '' NOT NULL'' else '''' end) || coalesce('' '' || p.rdb$default_source, '''') ' +
      'from rdb$procedure_parameters p join rdb$fields f on f.rdb$field_name = p.rdb$field_source ' +
      'where p.rdb$procedure_name = {o} and p.rdb$package_name is null and p.rdb$parameter_type = ' + IntToStr(aType) +
      ' order by p.rdb$parameter_number'));
  end;

begin
  Target := QuoteIdentifier(dbFirebird, aItem.Name);
  case aItem.Kind of
    ckTable: Result := BuildTable(aSession, aItem, '');
    ckView:
      Result := 'CREATE OR ALTER VIEW ' + Target + ' (' + StringReplace(Read(
        'select ''"'' || trim(trailing from rdb$field_name) || ''"'' from rdb$relation_fields where rdb$relation_name = {o} ' +
        'order by rdb$field_position'), LineEnding, ', ', [rfReplaceAll]) + ') AS' + LineEnding +
        Trim(Source('select rdb$view_source from rdb$relations where rdb$relation_name = {o}')) + ';';
    ckSequence:
      Result := 'CREATE SEQUENCE ' + Target + Read('select '' START WITH '' || rdb$initial_value || '' INCREMENT BY '' || ' +
        'rdb$generator_increment from rdb$generators where rdb$generator_name = {o}') + ';';
    ckTrigger:
      Result := Term('CREATE OR ALTER TRIGGER ' + Target + ' ' + Read(
        'select coalesce(''FOR "'' || trim(trailing from t.rdb$relation_name) || ''" '', '''') || ' +
        'trim(case when t.rdb$trigger_inactive = 1 then ''INACTIVE'' else ''ACTIVE'' end) || '' '' || ' + FIREBIRD_TRIGGER_TYPE +
        ' || '' POSITION '' || t.rdb$trigger_sequence || ascii_char(10) || t.rdb$trigger_source ' +
        'from rdb$triggers t where t.rdb$trigger_name = {o}'));
    ckProcedure:
      begin
        Inputs := Parameters(0);
        Outputs := Parameters(1);
        Result := 'CREATE OR ALTER PROCEDURE ' + Target;
        if Inputs <> '' then Result := Result + ' (' + LineEnding + '  ' + Inputs + ')';
        if Outputs <> '' then Result := Result + LineEnding + 'RETURNS (' + LineEnding + '  ' + Outputs + ')';
        Result := Term(Result + LineEnding + 'AS' + LineEnding +
          Source('select rdb$procedure_source from rdb$procedures where rdb$procedure_name = {o} and rdb$package_name is null'));
      end;
    ckFunction:
      begin
        Inputs := 'from rdb$function_arguments a join rdb$fields f on f.rdb$field_name = a.rdb$field_source ' +
          'join rdb$functions r on r.rdb$function_name = a.rdb$function_name and r.rdb$package_name is null ' +
          'where a.rdb$function_name = {o} and a.rdb$package_name is null and a.rdb$argument_position ';
        Outputs := Read('select ' + FIREBIRD_TYPE + ' ' + Inputs + '= r.rdb$return_argument');
        Inputs := Commas(Read('select ''"'' || trim(trailing from a.rdb$argument_name) || ''" '' || ' + FIREBIRD_TYPE +
          ' || trim(trailing from case when a.rdb$null_flag = 1 then '' NOT NULL'' else '''' end) || coalesce('' '' || a.rdb$default_source, '''') ' +
          Inputs + '<> r.rdb$return_argument order by a.rdb$argument_position'));
        Result := 'CREATE OR ALTER FUNCTION ' + Target;
        if Inputs <> '' then Result := Result + ' (' + LineEnding + '  ' + Inputs + ')';
        Result := Term(Result + LineEnding + 'RETURNS ' + Outputs + LineEnding + 'AS' + LineEnding +
          Source('select rdb$function_source from rdb$functions where rdb$function_name = {o} and rdb$package_name is null'));
      end;
    ckPackage:
      begin
        Result := 'SET TERM ^ ;' + LineEnding + LineEnding + 'CREATE OR ALTER PACKAGE ' + Target + LineEnding + 'AS' + LineEnding +
          TrimRight(Source('select rdb$package_header_source from rdb$packages where rdb$package_name = {o}')) + '^';
        Inputs := TrimRight(Read('select rdb$package_body_source from rdb$packages where rdb$package_name = {o}'));
        if Inputs <> '' then
          Result := Result + LineEnding + LineEnding + 'RECREATE PACKAGE BODY ' + Target + LineEnding + 'AS' + LineEnding + Inputs + '^';
        Result := Result + LineEnding + LineEnding + 'SET TERM ; ^';
      end;
    else Result := '';
  end;
end;

function MSSQLDDL(aSession: TDBSession; aItem: TCatalogItem): String;
begin
  case aItem.Kind of
    ckTable:
      begin
        { Sem esta permissão o servidor omite valores padrão e regras, em vez de
          recusar a leitura. }
        if ReadText(aSession, Fill(dbMSSQL, 'select has_perms_by_name(quotename({s}) + ''.'' + quotename({o}), ' +
           '''OBJECT'', ''VIEW DEFINITION'')', aItem.Schema, aItem.Name)) <> '1' then
          raise Exception.Create('O usuário da conexão não tem permissão (VIEW DEFINITION) para ver a definição completa desta tabela.');
        Result := BuildTable(aSession, aItem, '');
      end;
    ckSequence:
      Result := 'CREATE SEQUENCE ' + QualifiedName(dbMSSQL, aItem.Schema, aItem.Name, '') + ReadText(aSession, Fill(dbMSSQL,
        'select '' AS '' + type_name(user_type_id) + '' START WITH '' + cast(start_value as varchar(40)) + '' INCREMENT BY '' + ' +
        'cast(increment as varchar(40)) + '' MINVALUE '' + cast(minimum_value as varchar(40)) + '' MAXVALUE '' + ' +
        'cast(maximum_value as varchar(40)) + case when is_cycling = 1 then '' CYCLE'' else '''' end from sys.sequences ' +
        'where schema_name(schema_id) = {s} and name = {o}', aItem.Schema, aItem.Name)) + ';';
    ckSynonym:
      Result := 'CREATE SYNONYM ' + QualifiedName(dbMSSQL, aItem.Schema, aItem.Name, '') + ' FOR ' + aItem.Detail + ';';
    else
    begin
      Result := ReadText(aSession, Fill(dbMSSQL,
        'select object_definition(object_id(quotename({s}) + ''.'' + quotename({o})))', aItem.Schema, aItem.Name));
      if Result = '' then
        raise Exception.Create('A definição está criptografada ou o usuário não tem permissão para vê-la.');
    end;
  end;
end;

function OracleDDL(aSession: TDBSession; aItem: TCatalogItem): String;
const
  TYPES: array[ckTable..ckSynonym] of String = ('TABLE', 'VIEW', 'MATERIALIZED_VIEW', 'SEQUENCE', 'TRIGGER', 'PROCEDURE',
    'FUNCTION', 'PACKAGE', 'SYNONYM');
begin
  { Triggers e packages têm dois comandos; o Oracle os separa quando pedido. Vale
    só para esta sessão. }
  RunStatement(aSession, 'begin dbms_metadata.set_transform_param(dbms_metadata.session_transform, ''SQLTERMINATOR'', true); end;').Free;
  Result := Trim(ReadText(aSession, Fill(dbOracle, 'select dbms_metadata.get_ddl(''' + TYPES[aItem.Kind] +
    ''', {o}, {s}) from dual', aItem.Schema, aItem.Name)));
end;

function BuildSelect(aSession: TDBSession; aItem: TCatalogItem; const aDefaultSchema: String): String;
var
  Columns: TObjectList;
  i: Integer;
begin
  Result := '';
  Columns := LoadCatalog(aSession, ckColumn, aItem.Schema, aItem.Name);
  try
    for i := 0 to Columns.Count - 1 do
    begin
      if i > 0 then Result := Result + ',' + LineEnding + '  ';
      Result := Result + QuoteIdentifier(aSession.DBType, TCatalogItem(Columns[i]).Name);
    end;
    if Columns.Count = 0 then Result := '*';
  finally
    Columns.Free;
  end;
  Result := 'SELECT ' + Result + LineEnding + 'FROM ' +
    QualifiedName(aSession.DBType, aItem.Schema, aItem.Name, aDefaultSchema) + ';';
end;

{ Coluna calculada ou numerada pelo banco, que não recebe valor. }
function IsGenerated(aType: TDBType; const aDetail: String): Boolean;
var
  Content: String;
begin
  Content := ' ' + UpperCase(aDetail);
  Result := (Pos(' GENERATED', Content) > 0) or (Pos(' AUTO_INCREMENT', Content) > 0) or
    (Pos(' COMPUTED BY', Content) > 0) or (Pos(' DEFAULT NEXTVAL(', Content) > 0) or
    ((aType = dbMSSQL) and ((Pos(' IDENTITY(', Content) > 0) or StartsStr(' AS ', Content)));
end;

{ Colunas da chave primária entre aColumns; vazia se não houver ou se não puder
  ser reconhecida. }
procedure FindPrimaryKey(aSession: TDBSession; aItem: TCatalogItem; aColumns: TObjectList; aFound: TStrings);
var
  Keys: TObjectList;
  Parts: TStringList;
  Content, Name: String;
  i, j, First, Last: Integer;
begin
  Keys := LoadCatalog(aSession, ckKey, aItem.Schema, aItem.Name);
  Parts := TStringList.Create;
  try
    for i := 0 to Keys.Count - 1 do
    begin
      Content := TCatalogItem(Keys[i]).Detail;
      if (TCatalogItem(Keys[i]).Name <> 'PRIMARY KEY') and not StartsStr('PRIMARY KEY', Content) then Continue;
      First := Pos('(', Content);
      Last := RPos(')', Content);
      Parts.Text := StringReplace(Copy(Content, First + 1, Last - First - 1), ', ', LineEnding, [rfReplaceAll]);
      for j := 0 to Parts.Count - 1 do
      begin
        Name := Trim(Parts[j]);
        if (aSession.DBType = dbMSSQL) and EndsStr(' DESC', Name) then Name := Copy(Name, 1, Length(Name) - 5);
        if (Length(Name) > 1) and (Name[1] in ['"', '[', '`']) then
          Name := StringReplace(Copy(Name, 2, Length(Name) - 2), StringOfChar(Name[Length(Name)], 2), Name[Length(Name)], [rfReplaceAll]);
        First := 0;
        while (First < aColumns.Count) and (TCatalogItem(aColumns[First]).Name <> Name) do Inc(First);
        if First = aColumns.Count then
        begin
          aFound.Clear;
          Exit;
        end;
        aFound.Add(Name);
      end;
      Exit;
    end;
  finally
    Parts.Free;
    Keys.Free;
  end;
end;

{ INSERT, UPDATE ou DELETE com <coluna> no lugar de cada valor. Assim como está, o
  comando é recusado por qualquer banco, e não pode alterar dados por engano. }
function BuildChange(aSession: TDBSession; aItem: TCatalogItem; aScript: TScriptKind; const aDefaultSchema: String): String;
var
  Columns: TObjectList;
  Key: TStringList;
  Column: TCatalogItem;
  Target, Names, Values, Condition, Quoted: String;
  i: Integer;
begin
  Target := QualifiedName(aSession.DBType, aItem.Schema, aItem.Name, aDefaultSchema);
  Names := '';
  Values := '';
  Condition := '';
  Key := TStringList.Create;
  Key.CaseSensitive := True;
  Columns := nil;
  try
    Columns := LoadCatalog(aSession, ckColumn, aItem.Schema, aItem.Name);
    if Columns.Count = 0 then
      raise Exception.Create('A tabela não foi encontrada ou não tem colunas visíveis para este usuário.');
    if (aScript <> skInsert) and (ckKey in ObjectKinds(aSession.DBType, ckTable)) then
      FindPrimaryKey(aSession, aItem, Columns, Key);
    for i := 0 to Columns.Count - 1 do
    begin
      Column := TCatalogItem(Columns[i]);
      Quoted := QuoteIdentifier(aSession.DBType, Column.Name);
      if Key.IndexOf(Column.Name) >= 0 then
      begin
        if Condition <> '' then Condition := Condition + LineEnding + '  AND ';
        Condition := Condition + Quoted + ' = <' + Column.Name + '>';
        Continue;
      end;
      if IsGenerated(aSession.DBType, Column.Detail) then Continue;
      if Names <> '' then
      begin
        Names := Names + ',' + LineEnding + '  ';
        Values := Values + ',' + LineEnding + '  ';
      end;
      if aScript = skUpdate then
        Names := Names + Quoted + ' = <' + Column.Name + '>'
      else
        Names := Names + Quoted;
      Values := Values + '<' + Column.Name + '>';
    end;
  finally
    Columns.Free;
    Key.Free;
  end;
  if Condition = '' then Condition := '<condição>';
  case aScript of
    skInsert: Result := 'INSERT INTO ' + Target + ' (' + LineEnding + '  ' + Names + LineEnding + ') VALUES (' + LineEnding +
      '  ' + Values + LineEnding + ');';
    skUpdate: Result := 'UPDATE ' + Target + LineEnding + 'SET ' + Names + LineEnding + 'WHERE ' + Condition + ';';
    else Result := 'DELETE FROM ' + Target + LineEnding + 'WHERE ' + Condition + ';';
  end;
end;

function BuildScript(aSession: TDBSession; aItem: TCatalogItem; aScript: TScriptKind; const aDefaultSchema: String): String;
begin
  if aScript in [skInsert, skUpdate, skDelete] then
    Exit(BuildChange(aSession, aItem, aScript, aDefaultSchema));
  if aScript in [skSelect, skOpen] then
    Exit(BuildSelect(aSession, aItem, aDefaultSchema));
  if aItem.Kind = ckIndex then
    Exit(aItem.Id + ';');
  case aSession.DBType of
    dbSQLite3:
      Result := ReadText(aSession, Fill(dbSQLite3, 'select sql || '';'' from sqlite_master where sql is not null and ' +
        IfThen(aItem.Kind = ckTable, 'tbl_name = {o} and type in (''table'', ''index'') order by type desc, name',
        'name = {o} and type in (''view'', ''trigger'')'), '', aItem.Name));
    dbPostgres: Result := PostgresDDL(aSession, aItem);
    dbMySQL, dbMariaDB: Result := MySQLDDL(aSession, aItem);
    dbFirebird: Result := FirebirdDDL(aSession, aItem);
    dbMSSQL: Result := MSSQLDDL(aSession, aItem);
    dbOracle: Result := OracleDDL(aSession, aItem);
    else Result := '';
  end;
  if Trim(Result) = '' then
    raise Exception.Create('O objeto não foi encontrado. Atualize a lista e tente novamente.');
end;

end.
