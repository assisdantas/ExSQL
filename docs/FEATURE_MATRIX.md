# Matriz de funcionalidades

Situação após a Fase 1. "Testado" inclui os testes automatizados com SQLite.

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
| Criar | Com defeito | D05 |
| Editar | Com defeito | D06 |
| Excluir | Com defeito | D07 |
| Duplicar | Com defeito | Aceita nome repetido, D05 |
| Conectar | Com defeito | D05, D06; bloqueia a tela |
| Desconectar | Com defeito | Avisa sobre pendências; D07, D18 |
| Biblioteca do driver | Com defeito | O valor é salvo e ignorado, D13 |
| Testar conexão, reconectar, favoritos e grupos | Ausente | |

### Conectores

Existe código de configuração para os oito tipos. **Somente o SQLite foi exercitado pela tela principal; nenhum servidor foi validado.**

| Tipo | Biblioteca cliente neste ambiente |
|---|---|
| SQLite | Incluída no projeto |
| Oracle | `oci.dll` encontrada |
| PostgreSQL, MySQL, MariaDB, Firebird, SQL Server | Não encontrada no `PATH` |
| ODBC | Não verificada |

## Explorador

| Funcionalidade | Estado | Observação |
|---|---|---|
| Listar tabelas | Implementado | Falha aparece somente no log |
| Listar colunas e tipos | Com defeito | Nome sem delimitador, D15 |
| Schemas, views, índices, chaves, procedures e demais objetos | Ausente | |
| Gerar SELECT, copiar nome e obter DDL | Ausente | |

## Editor

| Funcionalidade | Estado | Observação |
|---|---|---|
| Várias abas | Com defeito | D03 |
| Realce de sintaxe | Parcial | Dialeto Sybase fixo para todos os bancos |
| Autocompletar | Parcial | Lista tabelas e colunas, sem contexto; D11 |
| Seleção automática de bloco | Testado | Digitar não substitui mais o bloco |
| Abrir arquivo | Com defeito | Substitui o conteúdo sem avisar, D10 |
| Salvar | Com defeito | D10 |
| Desfazer, refazer, copiar, colar e recortar | Implementado | |
| Trocar fonte | Parcial | Não é mantida após fechar |
| Localizar, substituir, formatar, comentar e recuperar documentos | Ausente | |

## Execução e transações

| Funcionalidade | Estado | Observação |
|---|---|---|
| Executar tudo ou a seleção | Testado | Preserva alterações pendentes |
| Executar script | Parcial | Preserva alterações; mostra só o último SELECT |
| Execução em segundo plano | Parcial | Uma por vez no aplicativo |
| Cancelar | Com defeito | D08 |
| Tempo de execução e linhas afetadas | Implementado | |
| Resultado de EXPLAIN, SHOW, VALUES e RETURNING | Com defeito | D12 |
| COMMIT e ROLLBACK | Testado | Pelos botões ou digitados |
| Aviso ao fechar aba com alterações | Implementado | |
| Aviso ao fechar o aplicativo com alterações | Testado | |
| Autocommit | Ausente | |
| Aviso para comandos destrutivos | Ausente | |

## Resultados, exportação e histórico

| Funcionalidade | Estado | Observação |
|---|---|---|
| Grade de resultados | Implementado | |
| Ordenar por coluna | Testado | Com LIMIT, a ordem muda quais linhas aparecem |
| Exportar CSV | Parcial | Bloqueia a tela em resultados grandes |
| JSON, XLSX, HTML, XML e SQL INSERT | Ausente | |
| Filtrar e pesquisar no resultado | Ausente | |
| Histórico por conexão | Com defeito | D16; só registra sucesso |
| Pesquisa, favoritos, limpeza e retenção | Ausente | |

## Segurança, testes e distribuição

| Funcionalidade | Estado | Observação |
|---|---|---|
| Proteção de senhas | Testado | DPAPI; somente Windows |
| Testes automatizados | Parcial | 36 testes; sem servidores |
| Integração contínua | Ausente | |
| Instalador e pacotes | Ausente | |
