# Compilação e testes

## Requisitos

- Windows com Lazarus 4.8 ou 5.0RC1 e FPC 3.2.2.
- Pacotes `dcpcrypt` e `dcpcrypt_laz`, disponíveis no Online Package Manager.

## Comandos

```powershell
scripts\build.ps1 -Test
```

| Opção | Efeito |
|---|---|
| `-Lazarus <pasta>` | Escolhe a instalação; também aceita a variável `LAZARUS_DIR` |
| `-Mode Default`, `Debug` ou `Release` | Modo de compilação. O Release gera `ExSQL.exe` |
| `-Test` | Compila e executa os testes |
| `-SkipApp` | Não compila o aplicativo |

O Lazarus incrementa o número de build em `project1.lpi` a cada compilação.

## Testes

Usam bancos SQLite temporários e uma pasta de dados própria; nunca a do usuário.

Os testes de servidores só rodam para as variáveis definidas:

| Variável | Banco |
|---|---|
| `EXSQL_TEST_POSTGRES` | PostgreSQL |
| `EXSQL_TEST_MYSQL`, `EXSQL_TEST_MARIADB` | MySQL e MariaDB |
| `EXSQL_TEST_FIREBIRD` | Firebird |
| `EXSQL_TEST_MSSQL`, `EXSQL_TEST_ORACLE` | SQL Server e Oracle |
| `EXSQL_TEST_ODBC` | ODBC |

O valor tem o formato `servidor|porta|banco|usuário|senha|biblioteca`. **Use apenas bancos de teste:** os testes criam e apagam tabelas, rotinas e outros objetos, inclusive um *foreign data wrapper* no PostgreSQL.

Para rodar só parte dos testes, informe um trecho do nome do conjunto: `exsql_tests POSTGRES`.
