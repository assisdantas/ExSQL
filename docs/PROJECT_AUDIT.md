# Auditoria do projeto

Data: 29/12/2026. Commit auditado: `7b526db`. Este documento registra o estado anterior à Fase 1.

## Resumo

O ExSQL já conecta, executa SQL em segundo plano, mostra resultados e grava histórico. O maior problema é o risco de **perda silenciosa de dados**: cada execução descarta a transação pendente da aba, e fechar o aplicativo não avisa sobre alterações não confirmadas. Também há falhas de isolamento entre abas e entre conexões.

Recomendação: corrigir os defeitos críticos antes de adicionar funcionalidades. A lista completa está em [TECHNICAL_DEBT.md](TECHNICAL_DEBT.md).

## Escopo e método

- Leitura integral dos arquivos `.pas`, `.lpr` e `.lpi`, e da estrutura dos formulários `.lfm`.
- Compilação de cópias isoladas do projeto.
- Abertura e encerramento dos executáveis gerados.
- Programa de teste com SQLDB e SQLite para confirmar comportamentos suspeitos.
- Consulta ao código-fonte da SQLDB (FPC 3.2.2) e do SynEdit.

**Não testado:** uso da interface além de abrir e fechar, conexão com servidores reais, Linux, vazamentos de memória e grandes volumes de dados.

## Compilação

| Ambiente | Projeto original | Observação |
|---|---|---|
| Lazarus 4.8, alvo Windows 32 bits | Compila | DCPcrypt e Zeos instalados |
| Lazarus 5.0RC1 / FPC 3.2.2, alvo Windows 64 bits | **Não compila** | Dois bloqueios, abaixo |

Bloqueios no Lazarus 5.0RC1:

1. O `.lpi` exige `zcomponent` e `zcomponentdesign` (Zeos), ausentes nessa instalação. Nenhuma unidade do projeto usa Zeos.
2. `umain.pas:347` e `umain.pas:1102` atribuem `TFont` a `TSynEdit.Font`, que nessa versão é `TSynControlFont`.

Em uma cópia, retirar os pacotes Zeos e trocar a atribuição por `Font.Assign` foi suficiente para compilar em 64 bits. Os executáveis de 32 e 64 bits abriram, responderam e encerraram com código 0.

## Inventário

| Item | Função | Situação |
|---|---|---|
| `project1.lpr` | Inicialização | Em uso |
| `umain.pas` (1.964 linhas) | Tela principal, execução, metadados, exportação e layout | Em uso; concentra responsabilidades |
| `uconnfactory.pas` | Criação e registro de conexões | Em uso |
| `ucreateconn.pas` | Cadastro de conexões | Em uso |
| `utils.pas` | Banco interno, histórico, cifra, log e plataforma | Em uso; mistura responsabilidades |
| `uhistory.pas`, `uabout.pas`, `usplash.pas` | Telas auxiliares | Em uso |
| `sqlite/x86`, `sqlite/x64` | DLL do SQLite, compilação de 30/07/2025 na versão x64 | Em uso |
| `bcrypt/` | Biblioteca de hash, com exemplos | **Sem uso** |
| `data/connections.db` | Banco interno e lista de tipos de conexão | Em uso |

Dependências reais: LCL, SynEdit, SQLDB e DCPcrypt. Não há testes, scripts de build, README nem licença na raiz.

## Banco interno

| Tabela | Conteúdo |
|---|---|
| `type` | Os oito tipos de conexão. Vem pronta no arquivo; o código não a cria |
| `connection` | Conexões cadastradas |
| `HISTORY` | Criada na inicialização, se não existir |

Não há controle de versão do esquema. Se o arquivo faltar, as tabelas `type` e `connection` não são recriadas.

## Dependências de sistema operacional

O código atual é específico do Windows: `umain.pas` usa a unidade `Windows` e `QueryPerformanceCounter`, os caminhos usam `\` fixo e a biblioteca é sempre `sqlite3.dll`. Banco, logs e layout ficam na pasta do executável, que costuma não permitir gravação em `Program Files`.

## Comportamentos confirmados por teste

| Teste em SQLite | Resultado |
|---|---|
| `INSERT` seguido de `SELECT`, na sequência usada pelo aplicativo | O `INSERT` foi desfeito; a contagem retornou 0 |
| Duas transações na mesma conexão | Erro: `cannot start a transaction within a transaction` |
| Trocar a transação da conexão com a anterior ativa | Erro: `Cannot assign transaction while old transaction active!` |
| Classificação de `EXPLAIN`, `SHOW` e `VALUES` | `stUnknown`; o aplicativo não abre o resultado |
| Classificação de `INSERT ... RETURNING` | `stInsert`; o aplicativo não abre o resultado |
| Cifrar a mesma senha duas vezes | Textos cifrados idênticos |
| Regra de ordenação com `ORDER BY` em subconsulta | SQL truncado e inválido |
| Regra de ordenação com `LIMIT` | O `LIMIT` é removido |
| Consulta com comentário `--` recuperada do histórico | O restante da consulta vira comentário |

A classificação foi medida com o conector SQLite; os demais conectores precisam ser verificados.
