# Mudanças

## 1.2.0

### Novo

- Instaladores para Windows em 64 e 32 bits, pacote `.deb` para Linux e `.dmg` para macOS.
- Uma sessão por aba, com execuções simultâneas, cancelamento, Commit, Rollback e autocommit.
- Explorador com schemas, views, chaves, índices, rotinas, triggers, sequências, usuários e DDL.
- Exportação para CSV, JSON, XLSX, HTML, XML e SQL INSERT.
- Histórico pesquisável, consultas favoritas e snippets.
- Autocompletar, formatação de SQL, recuperação de documentos e atalhos configuráveis.
- Criptografia por conexão no PostgreSQL, no MySQL, no MariaDB e no Firebird.
- Aviso antes de `DROP`, `TRUNCATE`, e `DELETE` ou `UPDATE` sem `WHERE`.
- Temas claro e escuro e ícones próprios.

### Corrigido

- Executar outra consulta desfazia as alterações ainda não confirmadas.
- Fechar o programa ou a aba descartava alterações e textos sem avisar.
- Conexões com o mesmo nome podiam ser confundidas.
- Itens da barra de menus sumiam no Windows.
- A janela podia abrir fora da tela depois de retirar um monitor.

### Alterado

- Os dados passaram da pasta do programa para a pasta do usuário. A primeira abertura copia as conexões e **mantém o arquivo antigo, com as senhas no formato anterior**. Veja [Segurança](docs/SECURITY.md).
- As senhas passaram a ser protegidas pelo sistema operacional e foram retiradas do histórico.
- O projeto adotou a licença GPL 3.0 ou posterior.
