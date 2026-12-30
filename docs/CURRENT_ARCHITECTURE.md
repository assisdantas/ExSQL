# Arquitetura atual

## Visão geral

Aplicação LCL de processo único. Os serviços não dependem de formulários.

| Unidade | Responsabilidade |
|---|---|
| `src/core/upaths` | Pastas e arquivos do aplicativo |
| `src/core/ulog` | Registro de erros |
| `src/core/uversion` | Versão gravada no executável |
| `src/core/udbtypes` | Tipos de banco e dados de uma conexão |
| `src/core/usettings` | Preferências |
| `src/infrastructure/uinternaldb` | Banco interno e migrações |
| `src/infrastructure/ucredentials` | Proteção de senhas pelo sistema operacional |
| `src/infrastructure/ukeyring` | Chaveiro do Linux e do macOS |
| `src/infrastructure/ulegacycipher` | Leitura de senhas antigas, só para migração |
| `src/infrastructure/uconnstore`, `uhistorystore` | Conexões cadastradas e histórico |
| `src/infrastructure/usavedsql` | Consultas favoritas e snippets |
| `src/infrastructure/uoracleconn` | Driver Oracle da SQLDB: textos em UTF-8, tipos adicionais e leitura em lotes |
| `src/infrastructure/umssqlconn` | Driver SQL Server da SQLDB: XML, tipos do CLR e decimais sem arredondamento |
| `src/infrastructure/ufirebirdconn` | Driver Firebird com opções da biblioteca cliente por conexão |
| `src/infrastructure/utextfile` | Arquivos de texto, com codificação preservada |
| `src/infrastructure/urecovery` | Cópias de documentos não salvos |
| `src/services/usqltext` | Análise léxica, divisão e classificação de SQL |
| `src/services/usqlformat`, `ucompletion` | Formatação e autocompletar |
| `src/services/udbsession` | Sessão de uma aba: conexão, transação e cancelamento |
| `src/services/uqueryexec` | Execução de instruções e thread |
| `src/services/uexport` | Exportação para arquivo, linha a linha |
| `src/services/usnippets` | Campos e recuo de um snippet |
| `src/services/usqlsecrets` | Oculta senhas em um texto SQL |
| `src/services/ucatalog` | Consultas ao catálogo, DDL e modelos de SELECT, INSERT, UPDATE e DELETE de cada banco |
| `src/services/umetadata` | Conexões abertas; lê o catálogo em segundo plano e guarda em cache |
| `src/ui/ueditortab` | Aba do editor: documento, execução e resultados |
| `src/ui/uexplorer` | Nós da árvore abaixo de uma conexão |
| `src/ui/upreferences`, `uexportform`, `usavedsqlform` | Preferências, exportação, favoritas e snippets |
| `src/ui/uicons` | Ícones do programa, lidos de `icons.res` |
| `src/ui/umessages` | Avisos, erros, confirmações e perguntas |
| `src/ui/umenubar` | Contorna um defeito da LCL que apagava os itens da barra de menus |
| `src/ui/ucocoa` | Contorna um defeito da LCL no macOS que usava controles já destruídos |
| `src/ui/utheme`, `udarkmode` | Escolha do tema, cores do editor e tema escuro no Windows |
| `src/ui/ublockselector` | Seleção automática do bloco SQL |
| `uconnfactory` | Configura cada driver e carrega a biblioteca cliente |
| `umain`, `ucreateconn`, `uhistory`, `uabout`, `usplash` | Telas |
| `utils` | Inicialização do banco interno e tratamento global de exceções |

## Inicialização

1. Lê as preferências e aplica o tema, antes de criar qualquer janela.
2. Exibe a tela de abertura e cria `frmMain` e `frmCreateConn`.
3. `CreateMainConnection` carrega o SQLite, cria ou migra o banco interno e o abre.
4. `LoadConnections` preenche a árvore; `LoadDatabaseTypes` preenche a lista de tipos.

Se o banco interno não abrir, o aplicativo mostra o erro e encerra.

## Migração do banco interno

Na primeira abertura, se não houver banco na pasta do usuário, o aplicativo copia `data\connections.db` da pasta do executável, protege as senhas novamente e só então grava o arquivo definitivo. **O arquivo antigo não é alterado nem apagado**, e continua com as senhas no formato antigo.

A versão do esquema fica em `PRAGMA user_version`. Alterações e novo número de versão são confirmados na mesma transação. Uma versão anterior do ExSQL não abre um banco já atualizado.

A versão 3 ampliou o histórico, criou as consultas salvas e **retirou as senhas** que o histórico antigo guardava. Essa retirada não pode ser desfeita.

A versão 4 acrescentou a criptografia ao cadastro de conexões. As conexões existentes ficam em "Automática", como antes.

## Conexões

Cada conexão aberta usa, no servidor:

- uma sessão de metadados, em `TMetadataService`, com thread e cache próprios;
- uma sessão por aba, em `TDBSession`, aberta só na primeira execução.

`TConnectionManager` registra as conexões abertas pelo código do cadastro, `codconn`. As sessões guardam uma cópia dos dados da conexão, então editar ou excluir o cadastro não as afeta.

| Tipo | Classe SQLDB | Porta |
|---|---|---|
| SQL Server | `TMSSQLTypedConnection` | Em `HostName` |
| Firebird | `TFirebirdConnection` | `Port` |
| PostgreSQL | `TPQConnection` | Em `Params` |
| MySQL e MariaDB | `TMySQL80Connection` | `Port` |
| SQLite | `TSQLite3Connection` | Não se aplica |
| Oracle | `TOracleConnection` | Em `HostName` |
| ODBC | `TODBCConnection` | No DSN ou na lista de parâmetros |

`uconnfactory` passa a cada driver a criptografia escolhida. Depois de conectar, `TDBSession` consulta o servidor e recusa a conexão se a criptografia exigida não estiver ativa. A SQLDB não aceita a opção equivalente do Firebird; `TFirebirdConnection` a acrescenta na chamada à biblioteca.

## Abas

`TEditorTab` reúne editor, sessão, resultados e mensagens. Abas diferentes não compartilham estado e podem executar ao mesmo tempo. `umain` cuida apenas da árvore, dos menus e dos diálogos.

## Execução e transações

1. `TEditorTab.ExecuteText` divide o texto em instruções, pede confirmação se houver comandos destrutivos e cria `TSQLExecThread`.
2. A thread conecta a sessão, se necessário, e chama `RunStatements`.
3. Cada resultado é copiado para um `TBufDataset`, até o limite de linhas. Por isso ele não depende da transação. As linhas vêm em blocos quando o driver permite; veja [DATABASE_SUPPORT.md](DATABASE_SUPPORT.md).
4. `ThreadDone`, na thread principal, mostra resultados e mensagens; `umain` grava o histórico, também de erros e cancelamentos.

O cancelamento usa o recurso de cada driver, em `TCancelThread`. Quando não há recurso ou ele não surte efeito, o usuário pode abandonar a execução: a thread fica dona da sessão antiga até o banco responder, e a aba recebe uma sessão nova.

`TTabTransaction` separa dois casos:

- **Com trabalho pendente:** a transação é mantida até Commit ou Rollback, e o aplicativo avisa antes de descartá-la.
- **Somente leitura:** a transação é reiniciada a cada execução, para enxergar dados atuais.

Um comando só é considerado leitura quando isso é seguro. Na dúvida, como em um `SELECT` que chama função desconhecida, a transação é tratada como pendente.

Se um comando isolado falhar sem trabalho anterior, a transação é encerrada. Se já houver trabalho, ou se for um script, ela continua aberta para o usuário decidir. No PostgreSQL, após um erro, o servidor exige Rollback antes de aceitar outros comandos.

A gravação do histórico roda na thread principal.

## Comandos destrutivos

`FindDestructive` reconhece `DROP`, `TRUNCATE`, e `DELETE` e `UPDATE` sem `WHERE`, inclusive em CTEs, blocos e lotes. A pergunta é única por execução, mostra as linhas e avisa quando o Rollback não resolverá. Pode ser desativada nas preferências.

É um aviso, não uma proteção: não examina o corpo de rotinas nem SQL montado em texto, e um `WHERE` que atinge todas as linhas, como `WHERE 1 = 1`, não gera pergunta.

## Exportação

`RunStatement` pode entregar as linhas a um `TRowSink`, em vez de guardá-las na memória. `TFileExporter` é a implementação que grava arquivos.

- **Todas as linhas:** a consulta é refeita na thread da aba e gravada à medida que chega.
- **Linhas já carregadas:** saem da grade, na thread principal, que continua atendendo a tela.

A gravação usa um arquivo temporário ao lado do destino. Só no fim ele recebe o nome escolhido, então cancelar ou falhar preserva o arquivo que já existia.

## Histórico

O texto é gravado como foi escrito, até 1 MB. `MaskSecrets` troca senhas por `***` antes da gravação. Um texto mascarado ou cortado pode ser consultado e inserido no editor, mas não executado de novo nem salvo como favorito.

O reconhecimento de senhas é por padrões conhecidos, como `IDENTIFIED BY`, `PASSWORD` e colunas com nome de senha. **Uma senha em outro formato é gravada.** O registro pode ser desativado nas preferências.

## Tema e ícones

O Windows não oferece tema escuro completo para programas comuns, e a LCL usa as cores do sistema. `udarkmode` resolve isso só dentro do próprio processo:

- substitui, na tabela de importação do executável, as funções que informam cores e criam janelas e menus;
- aplica o tema escuro do Windows aos controles que têm um;
- desenha abas, grupos, caixas de seleção, menu principal e barra de status.

Limites:

- a troca de tema vale ao abrir o ExSQL de novo;
- exige Windows 10 versão 1903 ou mais recente; antes disso, e em alto contraste, o tema é o claro;
- as janelas do próprio Windows, como abrir e salvar arquivo, seguem o tema do sistema;
- o modo escuro usa funções do `uxtheme.dll` sem documentação pública. Se faltarem, o tema é o claro.

Os ícones são desenhos próprios, em `images\icons`. `scripts\icons.ps1` gera as versões para tema claro e escuro.

## Dados locais

| Dado | Arquivo |
|---|---|
| Conexões, histórico, favoritas e snippets | `connections.db` |
| Posição da janela e do explorador | `layout.ini` |
| Preferências, tema, painéis e atalhos | `settings.ini` |
| Documentos não salvos | `recovery\` |
| Erros | `logs\error.log` |

Ficam em `%LOCALAPPDATA%\ExSQL`. A variável `EXSQL_DATA_DIR` permite usar outra pasta.

## Direção proposta

- Criar interfaces somente quando houver mais de uma implementação ou necessidade de teste isolado.
