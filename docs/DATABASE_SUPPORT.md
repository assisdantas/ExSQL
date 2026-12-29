# Suporte por banco de dados

## Situação

| Banco | Versão testada | Biblioteca cliente usada | Resultado em 64 bits | Resultado em 32 bits |
|---|---|---|---|---|
| SQLite | Incluída no projeto | Incluída no projeto | Aprovado | Aprovado |
| PostgreSQL | 17 | `libpq.dll` | Aprovado | Não testado |
| MySQL | 8.0.46 | `libmysql.dll` 8.0.40 | Aprovado | Não testado |
| MariaDB | 11.8.10 | `libmysql.dll` 8.0.40 | Aprovado | Não testado |
| Firebird | 5.0 | `fbclient.dll` | Aprovado | A biblioteca disponível era antiga demais para o servidor |
| ODBC | Driver do Microsoft Access | Gerenciador do Windows | Aprovado | Aprovado |
| SQL Server | — | `dblib` | **Não validado** | **Não validado** |
| Oracle | — | `oci.dll` | **Não validado** | **Não validado** |

"Aprovado" cobre conexão, senha incorreta, tipos e acentos, transações, sessões independentes, scripts, cancelamento quando há suporte e metadados.

## Cancelamento

| Banco | Como funciona |
|---|---|
| SQLite, PostgreSQL, Firebird | Recurso próprio do driver |
| MySQL, MariaDB | `KILL QUERY` por uma segunda conexão |
| SQL Server, Oracle, ODBC | Sem suporte; só é possível abandonar a execução |

Abandonar libera a aba com uma nova conexão. O comando pode continuar no banco até terminar.

## Limitações conhecidas

- A biblioteca cliente precisa ter a mesma arquitetura do ExSQL, 32 ou 64 bits.
- O ExSQL usa uma única biblioteca por tipo de banco. Para trocar, é preciso reiniciá-lo. MySQL e MariaDB contam como o mesmo tipo.
- PostgreSQL e MySQL entregam o resultado completo ao cliente. O limite de linhas reduz o que é exibido, não o que trafega.
- No PostgreSQL, após um erro dentro da transação, é preciso usar Rollback antes de continuar.
- No MySQL, no MariaDB e no Oracle, comandos como `CREATE TABLE` confirmam a transação sozinhos.
- No ODBC, o campo Banco aceita o nome do DSN ou uma lista como `Driver={...};DBQ=...`.
