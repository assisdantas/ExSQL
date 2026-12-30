# Compilação e testes

## Requisitos

- Lazarus 4.8 e FPC 3.2.2 no Windows; no Linux, também o Lazarus 4.0.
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

O Lazarus incrementa o número de build em `exsql.lpi` a cada compilação. No Linux, use `lazbuild exsql.lpi`.

## Pacotes

A versão vem de `exsql.lpi`, em *Opções do projeto > Informações da versão*. Ao mudá-la, atualize também `ProductVersion`. Os arquivos saem em `dist`:

| Sistema | Comando | Requisitos |
|---|---|---|
| Windows | `scripts\package.ps1` | Inno Setup 6.6 ou mais novo e um Lazarus de 64 e outro de 32 bits |
| Debian e Ubuntu | `scripts/package-linux.sh` | `lazbuild`, `lcl-gtk2` e `dpkg-deb` |
| macOS | `scripts/package-macos.sh` | Um Mac com `lazbuild` |

O roteiro `.github/workflows/macos.yml` gera o pacote do macOS a cada envio para a `main`, roda os testes e abre o programa. O Free Pascal para macOS não inclui `mssqlconn`; o roteiro mostra como compilá-lo.

No macOS com Apple Silicon, o Free Pascal 3.2.4 corrompe datas quando o `heaptrc` está ativo, como no modo Debug. O roteiro compila os testes sem ele, e o modo Release não o usa.

## Site

A página do projeto fica em `site` e usa as imagens de `images`. O roteiro `.github/workflows/site.yml` a publica no GitHub Pages quando uma das duas pastas muda na `main`. Ao lançar uma versão, atualize em `site/index.html` o número, os links e os tamanhos dos pacotes.

## Ícones

Depois de alterar um desenho em `images\icons` ou `images\exsql.svg`, gere os arquivos usados na compilação:

```powershell
scripts\icons.ps1
```

`exsql.res` também contém o ícone do programa. Apague-o antes de compilar para que o Lazarus o gere de novo.

## Testes

Usam bancos SQLite temporários e uma pasta de dados própria; nunca a do usuário.

No Linux, os testes de tela precisam de um gerenciador de janelas e de um chaveiro desbloqueado.

Os testes de servidores só rodam para as variáveis definidas:

| Variável | Banco |
|---|---|
| `EXSQL_TEST_POSTGRES` | PostgreSQL |
| `EXSQL_TEST_MYSQL`, `EXSQL_TEST_MARIADB` | MySQL e MariaDB |
| `EXSQL_TEST_FIREBIRD` | Firebird |
| `EXSQL_TEST_MSSQL`, `EXSQL_TEST_ORACLE` | SQL Server e Oracle |
| `EXSQL_TEST_ODBC` | ODBC |

O valor tem o formato `servidor|porta|banco|usuário|senha|biblioteca`. **Use apenas bancos de teste:** os testes criam e apagam tabelas, rotinas e outros objetos, inclusive um *foreign data wrapper* no PostgreSQL.

Para testar também a criptografia, defina `EXSQL_TEST_TLS_CA` com o certificado, em PEM, da autoridade que assinou o do servidor. Copie um certificado de outra autoridade para o mesmo caminho com `.outra` no fim. O certificado do servidor deve valer só para `localhost`, e o servidor deve ser informado como `127.0.0.1`. O Firebird precisa aceitar conexões com e sem criptografia (`WireCrypt = Enabled`).

Para rodar só parte dos testes, informe um trecho do nome do conjunto: `exsql_tests POSTGRES`.
