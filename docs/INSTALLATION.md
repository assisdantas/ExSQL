# Instalação

## Windows

Requer Windows 10 ou 11.

1. Execute `ExSQL-<versão>-x64-setup.exe`.
2. Escolha instalar só para você, sem administrador, ou para todos os usuários.

Use a versão `x86` apenas se a biblioteca cliente do seu banco for de 32 bits. As duas podem ficar instaladas juntas e compartilham conexões e histórico.

O instalador não tem assinatura digital, e o Windows pode exibir um aviso. Confira o SHA-256 do arquivo antes de continuar:

```powershell
Get-FileHash .\ExSQL-1.2.0-x64-setup.exe
```

Para atualizar, execute o instalador novo. Salve seus textos e feche o ExSQL antes.

## Linux

Pacote para sistemas de 64 bits, testado no Debian 13 e no Ubuntu 24.04:

```sh
sudo apt install ./exsql_1.2.0_amd64.deb
```

As senhas ficam protegidas pelo chaveiro da sessão, como o GNOME Keyring. **Sem um chaveiro ativo, o ExSQL não salva nem usa senhas.**

## macOS

O roteiro `macOS` do GitHub Actions gera um `.dmg` para Apple Silicon. Abra-o e copie o ExSQL para a pasta Aplicativos. O pacote não tem assinatura da Apple, por isso o sistema bloqueia a primeira abertura; libere em Ajustes do Sistema > Privacidade e Segurança.

Os testes automáticos passam no macOS 26, com SQLite e PostgreSQL 17. O uso diário, a liberação da primeira abertura, os Macs com Intel e os outros bancos não foram testados.

No PostgreSQL, instale `libpq` pelo Homebrew e informe o arquivo `libpq.dylib` no campo Biblioteca.

## Biblioteca cliente

O SQLite já funciona após a instalação. Os outros bancos precisam da biblioteca do fabricante, **com a mesma arquitetura do ExSQL**. Informe o arquivo no campo Biblioteca da conexão, ou deixe em branco se o sistema já o encontra.

| Banco | Windows | Linux |
|---|---|---|
| PostgreSQL | `libpq.dll` | pacote `libpq5` |
| MySQL, MariaDB | `libmysql.dll` | biblioteca cliente do MySQL (não testado) |
| Firebird | `fbclient.dll` 3.0 ou posterior | pacote `libfbclient2` (não testado) |
| SQL Server | `dblib.dll`, do FreeTDS, ou o driver ODBC da Microsoft | FreeTDS (não testado) |
| Oracle | `oci.dll`, do Instant Client | Instant Client (não testado) |
| ODBC | Driver do banco | `unixodbc` e o driver do banco (não testado) |

## Seus dados

| Sistema | Pasta |
|---|---|
| Windows | `%LOCALAPPDATA%\ExSQL` |
| Linux e macOS | `~/.local/share/exsql` |

Ela guarda conexões, histórico, favoritas, preferências e cópias de textos não salvos. Desinstalar o programa não a apaga; exclua-a manualmente se não precisar mais dela. A variável `EXSQL_DATA_DIR` indica outra pasta.
