# Roadmap de desenvolvimento

Cada etapa só termina com o projeto compilando, testes do seu escopo aprovados e [FEATURE_MATRIX.md](FEATURE_MATRIX.md) atualizada.

## Fase 1 — Fundação (concluída)

Objetivo: impedir perda de dados e permitir compilar e testar com segurança.

| Ordem | Tarefa | Itens | Critério de aceite |
|---|---|---|---|
| 1 | Corrigir o build | T01, T02, T03, T11 | Compila no Lazarus 4.8 e no 5.0RC1, sem Zeos |
| 2 | Criar projeto de testes e script de build | — | Testes executam por linha de comando |
| 3 | Preservar transações | D01, D02 | `INSERT` seguido de `SELECT` mantém os dados; fechar com pendências avisa |
| 4 | Corrigir ordenação e seleção automática | D04, D09 | Subconsulta e `LIMIT` preservados; digitação nunca substituída |
| 5 | Banco interno na pasta do usuário, com migrações | S02, T06, T07 | Conexões existentes migradas sem perda |
| 6 | Proteger credenciais | S01, S04, D14 | Senhas migradas; a chave antiga serve só para a migração |
| 7 | Separar serviços da tela principal | T04, T05, T08 | Execução e banco interno testáveis sem formulário |

Pendências levadas adiante:

- Decidir sobre a remoção da pasta `bcrypt/`: T08.
- Proteção de senhas no Linux, antes do pacote Linux: S01.

## Fase 2 — Conectividade (concluída)

- Identificar conexões por `codconn` e recriá-las após edição ou falha: D05, D06.
- Uma conexão física por aba: D03, D07.
- Usar a biblioteca informada: D13. Corrigir estados dos botões: D17, D18, D19.
- Testar conexão, reconectar, agrupar e marcar favoritas.
- Validar cada conector: conexão, execução, metadados e transação.

SQL Server e Oracle foram validados depois, junto com a Fase 5; no Oracle, só para leitura. Ver [DATABASE_SUPPORT.md](DATABASE_SUPPORT.md).

## Fase 3 — Editor (concluída)

- Arquivo por aba, alterações pendentes e recuperação: D10.
- Autocompletar em segundo plano, com cache e contexto: D11.
- Dialeto por conexão, localizar e substituir, formatar, comentar e atalhos.

## Fase 4 — Execução (concluída)

- Cancelamento próprio de cada driver: D08.
- Execuções simultâneas em abas diferentes.
- Divisão correta de scripts, com um resultado por instrução: D12.
- Autocommit configurável e carregamento limitado de grandes resultados.

## Fase 5 — Explorador (concluída)

- Schemas, views, chaves, índices, rotinas e demais objetos suportados por SGBD.
- Nomes delimitados pelo dialeto: D15. Gerar SELECT e obter DDL.
- Pendência: no Oracle, falta validar a gravação.

## Fase 6 — Produtividade (concluída)

- Histórico com texto original, resultado, pesquisa, retenção e proteção: D16, S03.
- Exportação sequencial para CSV, JSON, XLSX, HTML, XML e SQL INSERT.
- Snippets, consultas favoritas e geradores de INSERT, UPDATE e DELETE.
- Levados adiante: comparação de scripts, histórico de documentos e informações da sessão e do servidor. No Oracle, falta validar a exportação em SQL INSERT.

## Fase 7 — Interface (concluída)

- Temas claro, escuro e do sistema; painéis ajustáveis.
- Ícones próprios, indicadores de conexão e execução, mensagens consistentes.
- Nomes de componentes: T09. O nome `project1` foi trocado na Fase 10.

## Fase 8 — Segurança e desempenho (concluída)

- Opções de criptografia por conexão: S05. Aviso para comandos destrutivos.
- Leitura em blocos, limite de memória por resultado e verificação de vazamentos.
- Levados adiante: criptografia no SQL Server, no Oracle e por ODBC, e exportação em blocos no MySQL e no MariaDB.

## Fase 9 — Testes finais (concluída)

- Matriz completa por SGBD e regressão da interface: [TEST_MATRIX.md](TEST_MATRIX.md).
- Levados adiante: PostgreSQL, MySQL, MariaDB e Firebird em 32 bits, e gravação no Oracle.

## Fase 10 — Lançamento (concluída)

- Instaladores para Windows, pacote `.deb`, licença GPL 3.0 e documentação final: T09, T10.
- Senhas protegidas pelo chaveiro no Linux e no macOS.
- macOS validado por testes automáticos no GitHub Actions.
- Levados adiante: uso diário no macOS, assinar os instaladores e testar os demais bancos no Linux e no macOS.

## Riscos

| Risco | Tratamento |
|---|---|
| Uma conexão por aba aumenta sessões no servidor | Abrir sob demanda e fechar com a aba |
| Drivers SQLDB sem cancelamento público | Implementar por driver e documentar os que não suportarem |
| Migração das senhas depender da chave antiga | Manter a leitura antiga só durante a migração, com cópia de segurança |
| Linux exigir mudanças em caminhos e temporização | Remover dependências diretas do Windows na Fase 1 |
| Falta de servidores e licenças | Contêineres para bancos abertos; registrar o que não puder ser testado |

## Requisitos para validar os conectores

- Docker em execução para PostgreSQL, MySQL, MariaDB, Firebird e SQL Server.
- Bibliotecas cliente na mesma arquitetura do executável.
- Acesso a um ambiente de teste de Oracle. Nunca usar produção.
