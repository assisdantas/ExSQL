<p align="center"><img src="images/exsql90.png" alt="" width="90"></p>
<h1 align="center">ExSQL</h1>
<p align="center">Um cliente SQL pequeno, quase universal e gratuito.</p>
<p align="center"><a href="https://assisdantas.github.io/ExSQL/">Site do projeto</a></p>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="images/screenshot-dark.png">
  <img src="images/screenshot-light.png" alt="Janela do ExSQL com o explorador, o editor e os resultados de uma consulta">
</picture>

O ExSQL consulta e explora PostgreSQL, MySQL, MariaDB, Firebird, SQL Server, Oracle, SQLite e fontes ODBC em uma única janela.

## Recursos

- **Editor em abas:** realce de sintaxe, autocompletar, formatação, snippets e recuperação de textos não salvos.
- **Execução controlada:** uma sessão por aba, várias instruções por vez, Commit e Rollback explícitos e aviso antes de comandos destrutivos.
- **Explorador:** tabelas, views, chaves, índices, rotinas, usuários e geração de DDL.
- **Resultados:** ordenação e exportação para CSV, JSON, XLSX, HTML, XML e SQL.
- **Histórico e consultas favoritas**, com senhas ocultas no histórico.
- **Temas claro e escuro.**

## Instalação

Baixe o pacote do seu sistema na [versão mais recente](https://github.com/assisdantas/ExSQL/releases/latest).

| Sistema | Pacote | Situação |
|---|---|---|
| Windows 10 ou 11 | `ExSQL-<versão>-x64-setup.exe` ou `-x86-setup.exe` | Testado no Windows 11 |
| Debian 13, Ubuntu 24.04 | `exsql_<versão>_amd64.deb` | Testado com SQLite e PostgreSQL |
| macOS 26, Apple Silicon | `ExSQL-<versão>-arm64.dmg` | Testes automáticos com SQLite e PostgreSQL |

Quase todos os bancos precisam da biblioteca cliente do fabricante. Veja [como instalar](docs/INSTALLATION.md) e [como configurar cada conexão](docs/CONNECTIONS.md).

## Documentação

- [Instalação](docs/INSTALLATION.md) e [conexões](docs/CONNECTIONS.md)
- [Suporte por banco](docs/DATABASE_SUPPORT.md) e [funcionalidades](docs/FEATURE_MATRIX.md)
- [Segurança](docs/SECURITY.md)
- [Compilação](docs/BUILD.md), [arquitetura](docs/CURRENT_ARCHITECTURE.md) e [testes](docs/TEST_MATRIX.md)
- [Mudanças por versão](CHANGELOG.md) e [como contribuir](CONTRIBUTING.md)

## English

ExSQL is a small, free SQL client for PostgreSQL, MySQL, MariaDB, Firebird, SQL Server, Oracle, SQLite and ODBC. It runs on Windows, Linux and macOS; the macOS build has only been tested automatically, on Apple Silicon. The interface and the documentation are in Brazilian Portuguese. [Download the latest release](https://github.com/assisdantas/ExSQL/releases/latest).

## Licença

Copyright (C) 2025-2026 Assis Dantas. Software livre sob a [GNU GPL 3.0](LICENSE) ou posterior, sem nenhuma garantia. Os [componentes de terceiros](THIRD_PARTY.md) têm licenças próprias.
