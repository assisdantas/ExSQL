# Matriz de funcionalidades

Situação após a Fase 4. "Testado" inclui os testes automatizados.

| Estado | Significado |
|---|---|
| Testado | Implementado e verificado em execução |
| Implementado | Código completo na leitura, ainda sem teste funcional |
| Parcial | Atende só a parte do esperado |
| Com defeito | Existe, mas tem falha identificada |
| Ausente | Não existe |

Os códigos `D` remetem a [TECHNICAL_DEBT.md](TECHNICAL_DEBT.md).

## Aplicação

| Funcionalidade | Estado | Observação |
|---|---|---|
| Abrir e encerrar | Testado | Windows, 32 e 64 bits |
| Salvar posição da janela | Implementado | Na pasta de dados do usuário |
| Registro de erros | Implementado | Sem rotação de arquivo |
| Temas claro e escuro | Ausente | |
| Linux | Ausente | Código específico do Windows |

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
| Tabelas de outros schemas | Parcial | O nome não inclui o schema, D15 |
| Schemas, views, índices, chaves, procedures e demais objetos | Ausente | |
| Gerar SELECT, copiar nome e obter DDL | Ausente | |

## Editor

| Funcionalidade | Estado | Observação |
|---|---|---|
| Várias abas | Testado | Uma sessão no banco por aba |
| Realce de sintaxe | Implementado | Dialeto conforme o banco; ODBC usa o padrão |
| Autocompletar | Testado | Tabelas, colunas e apelidos do comando atual |
| Seleção automática de bloco | Testado | |
| Abrir e salvar arquivo | Testado | Um arquivo por aba; preserva codificação e quebras de linha |
| Aviso de texto não salvo | Testado | Ao fechar a aba ou o aplicativo |
| Recuperar documentos | Testado | Cópia a cada 10 segundos, oferecida após encerramento inesperado |
| Localizar, próximo e anterior | Testado | |
| Substituir e ir para linha | Implementado | |
| Formatar SQL | Testado | Só consultas e comandos de dados; rotinas ficam como estão |
| Comentar e descomentar | Testado | |
| Recuo | Implementado | |
| Atalhos configuráveis | Testado | Em Editar > Preferências |
| Trocar fonte | Implementado | Mantida após fechar |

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
| Aviso para comandos destrutivos | Ausente | |

## Resultados, exportação e histórico

| Funcionalidade | Estado | Observação |
|---|---|---|
| Grade de resultados | Testado | Somente leitura; continua disponível após o Commit |
| Limite de linhas | Testado | 1.000 por padrão; "Carregar todas" refaz a consulta |
| Ordenar por coluna | Testado | Refaz a consulta; com LIMIT, muda quais linhas aparecem |
| Exportar CSV | Parcial | Bloqueia a tela em resultados grandes; avisa se o resultado está limitado |
| JSON, XLSX, HTML, XML e SQL INSERT | Ausente | |
| Filtrar e pesquisar no resultado | Ausente | |
| Histórico por conexão | Com defeito | D16; só registra sucesso |
| Pesquisa, favoritos, limpeza e retenção | Ausente | |

## Segurança, testes e distribuição

| Funcionalidade | Estado | Observação |
|---|---|---|
| Proteção de senhas | Testado | DPAPI; somente Windows |
| Testes automatizados | Testado | 77 locais e mais 9 por servidor configurado |
| Integração contínua | Ausente | |
| Instalador e pacotes | Ausente | |
