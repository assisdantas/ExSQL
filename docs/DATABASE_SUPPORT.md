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
| SQL Server | 2022 | `dblib.dll` (FreeTDS) distribuída pelo Free Pascal, versão 1.3 | Aprovado | Aprovado |
| Oracle | 19c | `oci.dll` 23.26 (64 bits) e 21 (32 bits) | Aprovado só para leitura | Aprovado só para leitura |

"Aprovado" cobre conexão, senha incorreta, tipos e acentos, transações, sessões independentes, scripts, cancelamento quando há suporte, metadados e, nos bancos com DDL, a recriação dos objetos pelo texto gerado.

"Aprovado só para leitura", no Oracle, cobre conexão, consultas, tipos e acentos, blocos PL/SQL sem alterações, explorador e geração de DDL. Gravação, transações, senha incorreta e a recriação pelo DDL ainda não foram testadas.

## Objetos no explorador

Tabelas, views, colunas, chaves, índices e triggers aparecem em todos, exceto no ODBC. Além deles:

| Banco | Objetos |
|---|---|
| SQLite | — |
| PostgreSQL | Bancos, schemas, views materializadas, sequências, procedures, funções, regras CHECK, usuários e permissões |
| MySQL | Schemas, procedures, funções, regras CHECK, usuários e permissões |
| MariaDB | Os do MySQL e sequências |
| Firebird | Sequências, procedures, funções, packages, regras CHECK, usuários e permissões |
| SQL Server | Bancos, schemas, sequências, procedures, funções, sinônimos, regras CHECK, usuários e permissões |
| Oracle | Schemas, views materializadas, sequências, procedures, funções, packages, sinônimos, regras CHECK, usuários e permissões |
| ODBC | Só tabelas e colunas, sem DDL |

Observações sobre o DDL:

- SQLite, MySQL, MariaDB e Oracle fornecem o texto original. No PostgreSQL, no Firebird e no SQL Server, o `CREATE TABLE` é montado a partir do catálogo e não inclui comentários, permissões nem opções de armazenamento.
- No Oracle, o DDL de objetos de outro usuário exige o papel `SELECT_CATALOG_ROLE`.
- No SQL Server, ver a definição de um objeto exige a permissão `VIEW DEFINITION`. Sem ela, o ExSQL avisa em vez de gerar um texto incompleto.
- Sequências e domínios usados por uma tabela não entram no DDL dela.
- No MySQL e no MariaDB, o texto não inclui o nome do schema.
- O explorador foi testado apenas nas versões da tabela acima. No MySQL anterior ao 8.0.16, no Firebird anterior ao 3.0 e no Oracle anterior ao 12.2, parte das categorias mostra erro, porque o catálogo não tem essas informações.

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
- No SQL Server, a `dblib.dll` precisa da `libiconv` que a acompanha, na mesma pasta.
- No SQL Server, a conexão feita com a `dblib.dll` testada não é cifrada, e servidores que exigem criptografia podem recusá-la. Use-a só em redes confiáveis.
- No SQL Server, uma leitura comum espera pelas alterações pendentes de outra sessão, inclusive de outra aba. O explorador lê sem esperar e pode mostrar objetos ainda não confirmados.
- No SQL Server, valores `money` acima de cerca de 900 bilhões podem perder precisão, e o valor máximo do tipo gera erro. `sql_variant`, `hierarchyid`, `geometry` e `geography` aparecem como bytes; converta-os na consulta para ler o conteúdo.
- No Oracle, o campo Banco recebe o *service name*.
- No Oracle, colunas de objeto, como `XMLTYPE`, e `LONG RAW` não são exibidas; a consulta mostra o nome da coluna. `NUMBER` sem precisão declarada é lido com até 15 algarismos.
- No ODBC, o campo Banco aceita o nome do DSN ou uma lista como `Driver={...};DBQ=...`.

## Exportação em SQL INSERT

Cada banco recebe literais no próprio formato. Há limites:

- Os INSERTs incluem todas as colunas do resultado. Colunas calculadas e, no SQL Server, `IDENTITY` precisam ser retiradas da consulta.
- No Oracle, textos com mais de 4.000 bytes e binários com mais de 2.000 não cabem em um literal. A reimportação ainda não foi testada nesse banco.
- No MySQL e no MariaDB, o texto supõe o modo padrão, em que a barra invertida é um caractere de escape.
