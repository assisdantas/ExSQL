# Matriz de funcionalidades

Situação após a Fase 10. "Testado" inclui os testes automatizados.

| Estado | Significado |
|---|---|
| Testado | Implementado e verificado em execução |
| Implementado | Código completo na leitura, ainda sem teste funcional |
| Parcial | Atende só a parte do esperado |
| Com defeito | Existe, mas tem falha identificada |
| Ausente | Não existe |

Os códigos `D` remetem a [TECHNICAL_DEBT.md](TECHNICAL_DEBT.md). Os resultados estão em [TEST_MATRIX.md](TEST_MATRIX.md).

## Aplicação

| Funcionalidade | Estado | Observação |
|---|---|---|
| Abrir e encerrar | Testado | Windows, 32 e 64 bits |
| Salvar posição da janela | Testado | Na pasta de dados do usuário; volta ao centro se o monitor não existir mais |
| Registro de erros | Testado | Sem rotação de arquivo |
| Temas claro, escuro e do sistema | Testado | Em Editar > Preferências; vale ao abrir de novo. Escuro a partir do Windows 10 1903 |
| Painéis ajustáveis | Testado | Explorador e mensagens podem ser ocultados; resultados abaixo ou ao lado do editor |
| Ícones | Testado | Próprios, em botões, menus e árvore; um por tipo de objeto |
| Indicadores de conexão e execução | Testado | Na árvore, nas abas e na barra de status |
| Linux | Testado | Debian 13 e Ubuntu 24.04, 64 bits; bancos testados: SQLite e PostgreSQL. O tema segue o do sistema |
| macOS | Testado | Só por testes automáticos, no macOS 26 com Apple Silicon; bancos testados: SQLite e PostgreSQL |

## Conexões

| Funcionalidade | Estado | Observação |
|---|---|---|
| Criar, editar, excluir e duplicar | Testado | Identificadas pelo código do cadastro; nomes iguais não se confundem |
| Conectar, desconectar e reconectar | Testado | Em segundo plano; avisa sobre pendências |
| Testar conexão | Testado | Mostra a versão do servidor quando o driver informa |
| Grupos e favoritas | Testado | |
| Biblioteca do driver | Testado | Opcional; uma por tipo de banco enquanto o ExSQL está aberto |

Os conectores validados estão em [DATABASE_SUPPORT.md](DATABASE_SUPPORT.md).

## Explorador

| Funcionalidade | Estado | Observação |
|---|---|---|
| Listar tabelas, colunas e tipos | Testado | Em segundo plano, com cache; "Atualizar objetos" recarrega |
| Schemas, views, chaves, índices, regras, rotinas, triggers, sequências e packages | Testado | Lidos ao expandir. Objetos por banco em [DATABASE_SUPPORT.md](DATABASE_SUPPORT.md) |
| Usuários e permissões | Testado | Sem permissão, a árvore mostra o motivo |
| Abrir tabela e gerar SELECT | Testado | Inclui o schema quando não é o padrão da conexão |
| Obter e copiar DDL | Testado | Abre em uma aba nova, sem executar |
| Gerar INSERT, UPDATE e DELETE | Testado | Só tabelas. `<coluna>` marca cada valor a preencher; não testado no Oracle |
| Copiar nome | Testado | Delimitado conforme o banco |
| Oracle | Parcial | Leitura e DDL validados no 19c; falta recriar os objetos pelo DDL |
| SQL Server | Testado | Validado no 2022, inclusive a recriação dos objetos pelo DDL |

## Editor

| Funcionalidade | Estado | Observação |
|---|---|---|
| Várias abas | Testado | Uma sessão no banco por aba |
| Realce de sintaxe | Implementado | Dialeto conforme o banco; ODBC usa o padrão |
| Autocompletar | Testado | Schemas, tabelas, views, colunas e apelidos do comando atual |
| Seleção automática de bloco | Testado | |
| Abrir e salvar arquivo | Testado | Um arquivo por aba; preserva codificação e quebras de linha |
| Aviso de texto não salvo | Testado | Ao fechar a aba ou o aplicativo |
| Recuperar documentos | Testado | Cópia a cada 10 segundos, oferecida após encerramento inesperado |
| Localizar, próximo e anterior | Testado | |
| Substituir e ir para linha | Testado | |
| Formatar SQL | Testado | Só consultas e comandos de dados; rotinas ficam como estão |
| Comentar e descomentar | Testado | |
| Recuo | Testado | |
| Atalhos configuráveis | Testado | Em Editar > Preferências |
| Snippets | Testado | Ctrl+J expande a abreviação antes do cursor ou abre a lista |
| Consultas favoritas | Testado | Ctrl+D salva; Ctrl+Shift+B abre a lista |
| Trocar fonte | Testado | Mantida após fechar; a janela de escolha é do Windows |

## Execução e transações

| Funcionalidade | Estado | Observação |
|---|---|---|
| Executar seleção, instrução atual ou script | Testado | F5, Ctrl+Enter e Shift+F5 |
| Um resultado por instrução | Testado | Para no primeiro erro e destaca a linha |
| Execuções simultâneas | Testado | Uma por aba |
| Cancelar | Testado | Depende do driver; sem suporte, é possível abandonar a execução |
| Tempo de execução e linhas afetadas | Testado | Por instrução |
| Resultado de EXPLAIN, SHOW, VALUES e RETURNING | Testado | |
| COMMIT e ROLLBACK | Testado | Pelos botões ou digitados |
| Autocommit | Testado | Por aba; padrão nas preferências |
| Aviso ao fechar com alterações | Testado | |
| Aviso para comandos destrutivos | Testado | DROP, TRUNCATE, e DELETE e UPDATE sem WHERE; pode ser desativado |

## Resultados, exportação e histórico

| Funcionalidade | Estado | Observação |
|---|---|---|
| Grade de resultados | Testado | Somente leitura; continua disponível após o Commit |
| Limite de linhas | Testado | 1.000 por padrão; "Carregar todas" refaz a consulta |
| Resultados grandes | Testado | Um milhão de linhas; memória limitada por resultado |
| Ordenar por coluna | Testado | Refaz a consulta; com LIMIT, muda quais linhas aparecem |
| Exportar CSV, JSON, XLSX, HTML e XML | Testado | Ctrl+E; linhas carregadas ou todas, com cancelamento |
| Exportar SQL INSERT | Testado | Reimportado em cada banco, exceto no Oracle |
| Filtrar e pesquisar no resultado | Ausente | |
| Histórico por aba e por conexão | Testado | Ctrl+Shift+H; texto original, resultado, tempo e linhas; senhas ocultas |
| Pesquisar, executar de novo, favoritar e limpar | Testado | Pede confirmação antes de repetir o que altera dados |
| Retenção | Testado | Em dias, nas preferências; por padrão nada é excluído |

## Segurança, testes e distribuição

| Funcionalidade | Estado | Observação |
|---|---|---|
| Proteção de senhas | Testado | DPAPI no Windows, chaveiro no Linux e Keychain no macOS |
| Criptografia da conexão | Testado | PostgreSQL, MySQL, MariaDB e Firebird; os demais não têm opção no driver |
| Testes automatizados | Testado | 127 locais, mais 16 por servidor configurado; 17 no PostgreSQL, no MySQL, no MariaDB e no SQL Server; 10 no ODBC; 9 no Oracle; mais 1 de criptografia |
| Integração contínua | Parcial | Só para macOS: compila, testa e gera o pacote |
| Instalador e pacotes | Testado | Windows em 64 e 32 bits, `.deb` e `.dmg`; sem assinatura digital |
