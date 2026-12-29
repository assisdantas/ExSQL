# Arquitetura atual

## Visão geral

Aplicação LCL de processo único. Os serviços não dependem de formulários.

| Unidade | Responsabilidade |
|---|---|
| `src/core/upaths` | Pastas e arquivos do aplicativo |
| `src/core/ulog` | Registro de erros |
| `src/core/udbtypes` | Tipos de banco e dados de uma conexão |
| `src/core/usettings` | Preferências |
| `src/infrastructure/uinternaldb` | Banco interno e migrações |
| `src/infrastructure/ucredentials` | Proteção de senhas pelo sistema operacional |
| `src/infrastructure/ulegacycipher` | Leitura de senhas antigas, só para migração |
| `src/infrastructure/uconnstore`, `uhistorystore` | Conexões cadastradas e histórico |
| `src/infrastructure/utextfile` | Arquivos de texto, com codificação preservada |
| `src/infrastructure/urecovery` | Cópias de documentos não salvos |
| `src/services/usqltext` | Análise léxica, divisão e classificação de SQL |
| `src/services/usqlformat`, `ucompletion` | Formatação e autocompletar |
| `src/services/udbsession` | Sessão de uma aba: conexão, transação e cancelamento |
| `src/services/uqueryexec` | Execução de instruções e thread |
| `src/services/umetadata` | Conexões abertas e metadados em segundo plano |
| `src/ui/ueditortab` | Aba do editor: documento, execução e resultados |
| `src/ui/upreferences` | Tela de preferências |
| `src/ui/ublockselector` | Seleção automática do bloco SQL |
| `uconnfactory` | Configura cada driver e carrega a biblioteca cliente |
| `umain`, `ucreateconn`, `uhistory`, `uabout`, `usplash` | Telas |
| `utils` | Inicialização do banco interno e tratamento global de exceções |

## Inicialização

1. Exibe a tela de abertura e cria `frmMain` e `frmCreateConn`.
2. `CreateMainConnection` carrega o SQLite, cria ou migra o banco interno e o abre.
3. `LoadConnections` preenche a árvore; `LoadDatabaseTypes` preenche a lista de tipos.

Se o banco interno não abrir, o aplicativo mostra o erro e encerra.

## Migração do banco interno

Na primeira abertura, se não houver banco na pasta do usuário, o aplicativo copia `data\connections.db` da pasta do executável, protege as senhas novamente e só então grava o arquivo definitivo. **O arquivo antigo não é alterado nem apagado**, e continua com as senhas no formato antigo.

A versão do esquema fica em `PRAGMA user_version`. Alterações e novo número de versão são confirmados na mesma transação.

## Conexões

Cada conexão aberta usa, no servidor:

- uma sessão de metadados, em `TMetadataService`, com thread e cache próprios;
- uma sessão por aba, em `TDBSession`, aberta só na primeira execução.

`TConnectionManager` registra as conexões abertas pelo código do cadastro, `codconn`. As sessões guardam uma cópia dos dados da conexão, então editar ou excluir o cadastro não as afeta.

| Tipo | Classe SQLDB | Porta |
|---|---|---|
| SQL Server | `TMSSQLConnection` | Em `HostName` |
| Firebird | `TIBConnection` | `Port` |
| PostgreSQL | `TPQConnection` | Em `Params` |
| MySQL e MariaDB | `TMySQL80Connection` | `Port` |
| SQLite | `TSQLite3Connection` | Não se aplica |
| Oracle | `TOracleConnection` | Em `HostName` |
| ODBC | `TODBCConnection` | No DSN ou na lista de parâmetros |

## Abas

`TEditorTab` reúne editor, sessão, resultados e mensagens. Abas diferentes não compartilham estado e podem executar ao mesmo tempo. `umain` cuida apenas da árvore, dos menus e dos diálogos.

## Execução e transações

1. `TEditorTab.ExecuteText` divide o texto em instruções e cria `TSQLExecThread`.
2. A thread conecta a sessão, se necessário, e chama `RunStatements`.
3. Cada resultado é copiado para um `TBufDataset`, até o limite de linhas. Por isso ele não depende da transação.
4. `ThreadDone`, na thread principal, mostra resultados e mensagens; `umain` grava o histórico.

O cancelamento usa o recurso de cada driver, em `TCancelThread`. Quando não há recurso ou ele não surte efeito, o usuário pode abandonar a execução: a thread fica dona da sessão antiga até o banco responder, e a aba recebe uma sessão nova.

`TTabTransaction` separa dois casos:

- **Com trabalho pendente:** a transação é mantida até Commit ou Rollback, e o aplicativo avisa antes de descartá-la.
- **Somente leitura:** a transação é reiniciada a cada execução, para enxergar dados atuais.

Um comando só é considerado leitura quando isso é seguro. Na dúvida, como em um `SELECT` que chama função desconhecida, a transação é tratada como pendente.

Se um comando isolado falhar sem trabalho anterior, a transação é encerrada. Se já houver trabalho, ou se for um script, ela continua aberta para o usuário decidir. No PostgreSQL, após um erro, o servidor exige Rollback antes de aceitar outros comandos.

Exportação CSV e gravação do histórico rodam na thread principal.

## Dados locais

| Dado | Arquivo |
|---|---|
| Conexões e histórico | `connections.db` |
| Posição da janela | `layout.ini` |
| Preferências e atalhos | `settings.ini` |
| Documentos não salvos | `recovery\` |
| Erros | `logs\error.log` |

Ficam em `%LOCALAPPDATA%\ExSQL`. A variável `EXSQL_DATA_DIR` permite usar outra pasta.

## Direção proposta

- Mover a exportação para um serviço que leia o resultado em sequência: Fase 6.
- Criar interfaces somente quando houver mais de uma implementação ou necessidade de teste isolado.
