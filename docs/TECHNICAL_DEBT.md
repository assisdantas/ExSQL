# Defeitos e dívida técnica

Os números de linha se referem ao commit auditado, `7b526db`.

## Situação após a Fase 1

| Itens | Situação |
|---|---|
| D01, D02, D04, D09, D14 | Corrigidos, com testes automatizados |
| S01 | Corrigido no Windows com DPAPI. A chave antiga continua em `ulegacycipher.pas`, só para migrar senhas |
| S02, T01, T02, T03, T06, T07, T11 | Corrigidos |
| S04 | Parcial: a senha sai do formulário ao fechar; a SQLDB ainda a mantém na conexão aberta |
| T04, T05 | Parcial: execução, análise de SQL e banco interno saíram das telas; metadados e exportação continuam em `umain.pas`, e `umain` e `ucreateconn` ainda se referenciam |
| T08 | Parcial: código sem uso removido; a pasta `bcrypt/` permanece |
| D07 | Parcial: desconectar ou excluir avisa sobre pendências, é impedido durante execução, e a aba desconectada não causa mais erro |
| Demais | Abertos |

**Evidência:** *teste* indica comportamento reproduzido em programa isolado com SQLDB e SQLite, ou em compilação; *leitura* indica conclusão pelo código, a confirmar pela interface durante a correção.

## Críticos: perda de dados ou execução indevida

| Código | Defeito | Local | Evidência |
|---|---|---|---|
| D01 | Toda execução faz rollback da transação pendente da aba. Um `INSERT` seguido de `SELECT` perde o `INSERT`; a mensagem só aparece depois | `umain.pas:283`, `umain.pas:293` | Teste |
| D02 | Fechar o aplicativo não verifica transações pendentes, que são desfeitas | `umain.pas:1862` | Leitura |
| D03 | Abas da mesma conexão compartilham o objeto de conexão. Abrir outra aba com transação ativa gera erro com a aba já parcialmente criada | `umain.pas:1127-1137` | Teste do erro; leitura do efeito |
| D04 | Ordenar por coluna corta o SQL no primeiro `ORDER BY`. Quebra subconsultas e remove `LIMIT` | `umain.pas:949`, `umain.pas:1815` | Teste |
| D05 | Conexões com o mesmo nome compartilham a conexão aberta. O SQL pode ser executado **no servidor errado** | `uconnfactory.pas:103` | Leitura |

## Altos

| Código | Defeito | Local | Evidência |
|---|---|---|---|
| D06 | Após falha ao conectar, o objeto antigo é reutilizado. Corrigir senha ou host não tem efeito até desconectar ou reiniciar | `uconnfactory.pas:105-113` | Leitura |
| D07 | Desconectar ou excluir libera a conexão com abas abertas ou consulta em andamento. A aba fica com `DataBase = nil`, e executar nela acessa referência nula | `umain.pas:1336`, `umain.pas:1392`, `umain.pas:790` | Teste do `nil`; leitura do efeito |
| D08 | O cancelamento fecha a conexão em uma thread enquanto outra a utiliza | `umain.pas:1804` | Leitura |
| D09 | Três segundos após um clique, o bloco é selecionado mesmo durante a digitação. A tecla seguinte pode substituir o texto | `umain.pas:377`, `umain.pas:427` | Leitura |
| D10 | Salvar sempre pede o nome do arquivo e sobrescreve sem confirmar. Após exportar CSV, o filtro continua em `.csv`. Fechar a aba não avisa sobre texto não salvo | `umain.pas:1590`, `umain.pas:1723` | Leitura |
| D11 | O autocompletar consulta as colunas de todas as tabelas na thread principal a cada troca de aba. Trava em bancos grandes e pode concorrer com uma execução | `umain.pas:1175` | Leitura |
| D12 | `EXPLAIN`, `SHOW`, `VALUES` e `RETURNING` são executados sem exibir resultado | `umain.pas:927` | Teste da classificação |

## Médios

| Código | Defeito | Local | Evidência |
|---|---|---|---|
| D13 | O campo Biblioteca é obrigatório para SQLite e ODBC, mas o valor nunca é usado | `ucreateconn.pas:338`, `uconnfactory.pas` | Leitura |
| D14 | A limpeza do formulário só apaga campos já vazios. Dados da conexão anterior, inclusive a senha recém-digitada, permanecem | `ucreateconn.pas:311` | Leitura |
| D15 | O nome da tabela é concatenado sem delimitador; falha com espaços, palavras reservadas ou outros schemas | `umain.pas:603` | Leitura |
| D16 | O histórico junta as linhas. Um comentário `--` anula o restante da consulta | `utils.pas:147` | Teste |
| D17 | O estado de Conectar e Desconectar não acompanha a seleção; `VerifyConnStatus` nunca é chamada | `umain.pas:476`, `umain.pas:1245` | Leitura |
| D18 | Com uma tabela selecionada, Desconectar usa o nome da tabela e altera os botões sem desconectar | `umain.pas:1340` | Leitura |
| D19 | `ConType` não define retorno quando o tipo não é encontrado | `umain.pas:1019` | Leitura |

## Segurança

| Código | Problema | Correção proposta |
|---|---|---|
| S01 | Senhas cifradas com chave fixa no código, sem IV aleatório nem autenticação | DPAPI ou Gerenciador de Credenciais no Windows; Secret Service no Linux; migração das senhas atuais |
| S02 | O banco versionado é o mesmo arquivo de trabalho do aplicativo, o que facilita publicar dados locais por engano | Criar o banco pelo aplicativo na pasta de dados do usuário e retirar o arquivo do repositório |
| S03 | O histórico guarda o SQL integral, inclusive senhas em comandos como `CREATE USER` | Mascarar comandos sensíveis e permitir desativar |
| S04 | Senhas permanecem em memória como texto | Reduzir o tempo de vida e não manter no formulário |
| S05 | Não há opções de TLS por conexão | Expor o que cada driver oferece |

## Estrutura e build

| Código | Problema |
|---|---|
| T01 | O `.lpi` exige Zeos, sem uso no código |
| T02 | `umain.pas` não compila no Lazarus 5.0RC1 |
| T03 | O modo Release gera um executável chamado `PCDAN7999` |
| T04 | `umain.pas` concentra interface, execução, metadados e exportação |
| T05 | Dependências circulares entre `utils`, `umain` e `uconnfactory` |
| T06 | Banco interno sem versão de esquema nem migrações |
| T07 | Dados gravados na pasta do executável |
| T08 | Código sem uso: `bcrypt/`, `GetSQLBlockAtCursor`, `VerifyConnStatus`, `SQLQuery1AfterOpen`, `SQLQuery1BeforeOpen`, `DestroyObject` e as globais `UsuarioWT`, `SenhaDB`, `AliasDB`, `UsuarioDB` e `CodRotina` |
| T09 | Nomes genéricos: `project1`, `Button1`, `MenuItem14` |
| T10 | Projeto sem licença na raiz; conferir os termos dos ícones Icons8 antes de distribuir |
| T11 | `project1.lps`, arquivo de sessão da IDE, está versionado |
