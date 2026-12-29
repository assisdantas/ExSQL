# Arquitetura atual

## Visão geral

Aplicação LCL de processo único. Os serviços não dependem de formulários.

| Unidade | Responsabilidade |
|---|---|
| `src/core/upaths` | Pastas e arquivos do aplicativo |
| `src/core/ulog` | Registro de erros |
| `src/infrastructure/uinternaldb` | Banco interno e migrações |
| `src/infrastructure/ucredentials` | Proteção de senhas pelo sistema operacional |
| `src/infrastructure/ulegacycipher` | Leitura de senhas antigas, só para migração |
| `src/infrastructure/uconnstore`, `uhistorystore` | Conexões cadastradas e histórico |
| `src/services/usqltext` | Análise léxica de SQL |
| `src/services/uqueryexec` | Execução, transação da aba e thread |
| `src/ui/ublockselector` | Seleção automática do bloco SQL |
| `uconnfactory` | Criação e registro das conexões abertas |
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

`TConnectionManager` guarda as conexões em duas coleções: `FConnections`, dona dos objetos, e `FActiveConnections`. **A chave é o nome da conexão**, que não é único no banco.

| Tipo | Classe SQLDB | Porta |
|---|---|---|
| SQL Server | `TMSSQLConnection` | Em `HostName` |
| Firebird | `TIBConnection` | `Port` |
| PostgreSQL | `TPQConnection` | Em `Params` |
| MySQL e MariaDB | `TMySQL80Connection` | `Port` |
| SQLite | `TSQLite3Connection` | Não se aplica |
| Oracle | `TOracleConnection` | Em `HostName` |
| ODBC | `TODBCConnection` | Usa o DSN |

## Abas

`CreateTabEdit` cria os componentes com a aba como `Owner` e os localiza depois por nome, com `FindComponent`:

| Nome | Classe |
|---|---|
| `TabSQLEditor` | `TSynEdit` |
| `TabTransac` | `TTabTransaction` |
| `TabSelector` | `TSQLBlockSelector` |
| `TabQuery`, `TabScript` | `TSQLQuery`, `TSQLScript` |
| `TabDataSource`, `TabGrid` | `TDataSource`, `TDBGrid` |

Cada aba tem sua transação, mas **todas as abas de uma conexão usam o mesmo objeto de conexão**. Cada nova aba também substitui a transação padrão desse objeto.

## Execução e transações

1. `PrepareExecSQL` valida o estado, desvincula a grade e cria `TSQLExecThread`.
2. A thread chama `RunStatement` ou `RunScript`.
3. `ExecutionThreadDone`, via `Synchronize`, atualiza a tela e grava o histórico.

`TTabTransaction` separa dois casos:

- **Com trabalho pendente:** a transação é mantida até Commit ou Rollback, e o aplicativo avisa antes de descartá-la.
- **Somente leitura:** a transação é reiniciada a cada execução, para enxergar dados atuais.

Um comando só é considerado leitura quando isso é seguro. Na dúvida, como em um `SELECT` que chama função desconhecida, a transação é tratada como pendente.

Se um comando isolado falhar sem trabalho anterior, a transação é encerrada. Se já houver trabalho, ou se for um script, ela continua aberta para o usuário decidir. No PostgreSQL, após um erro, o servidor exige Rollback antes de aceitar outros comandos.

Só uma execução é permitida por vez no aplicativo. O cancelamento fecha a conexão a partir da thread principal. Metadados, ordenação e exportação rodam na thread principal.

## Dados locais

| Dado | Arquivo |
|---|---|
| Conexões e histórico | `connections.db` |
| Posição da janela | `layout.ini` |
| Erros | `logs\error.log` |

Ficam em `%LOCALAPPDATA%\ExSQL`. A variável `EXSQL_DATA_DIR` permite usar outra pasta.

## Direção proposta

Os itens de `src/core` e `src/infrastructure`, e parte dos serviços, já foram extraídos.

Extração gradual, mantendo a aplicação compilável a cada passo:

| Camada | Conteúdo inicial | Origem |
|---|---|---|
| `src/core` | Caminhos, log e exceções | `utils` |
| `src/infrastructure` | Banco interno, migrações, credenciais e conectores | `utils`, `uconnfactory` |
| `src/services` | Sessão, execução, metadados, histórico e exportação | `umain`, `utils` |
| `src/ui` | Formulários e um frame por aba | Formulários atuais |

Contratos principais:

- **Sessão:** uma conexão física por aba, com transação e estado próprios, identificada por `codconn`.
- **Conector:** configura, conecta, cancela e informa o que cada SGBD suporta.
- **Dialeto:** divide instruções, delimita identificadores e classifica comandos.
- **Execução:** recebe SQL e sessão e devolve resultados, sem conhecer formulários.
- **Exportador:** lê o resultado em sequência, sem depender da grade.

Interfaces serão criadas somente quando houver mais de uma implementação ou necessidade de teste isolado.
