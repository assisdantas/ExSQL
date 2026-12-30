# Conexões

Em **Conexão > Nova conexão**, escolha o tipo de banco e preencha os campos. **Testar conexão** confere os dados sem salvar.

| Banco | Host e porta | Campo Banco |
|---|---|---|
| PostgreSQL | Servidor; porta 5432 | Nome do banco |
| MySQL, MariaDB | Servidor; porta 3306 | Nome do banco |
| Firebird | Servidor; porta 3050 | Caminho do arquivo no servidor, ou o apelido |
| SQL Server | Servidor; porta 1433 | Nome do banco |
| Oracle | Servidor; porta 1521 | *Service name* |
| SQLite | — | Caminho do arquivo |
| ODBC | — | Nome do DSN, ou uma lista como `Driver={...};Server=...` |

- **Biblioteca:** veja [Instalação](INSTALLATION.md#biblioteca-cliente). O ExSQL usa uma por tipo de banco; para trocar, reinicie o programa.
- **Charset:** deixe em branco para usar UTF-8 onde o banco permite.
- **Criptografia:** as opções por banco estão em [Suporte por banco](DATABASE_SUPPORT.md#criptografia-da-conexão).
- **Senha:** ao editar uma conexão, o campo vazio mantém a senha atual.

## Problemas comuns

| Mensagem ou sintoma | O que verificar |
|---|---|
| A biblioteca não é de 32 ou 64 bits, como este ExSQL | Instale a biblioteca ou o ExSQL na outra arquitetura |
| Não foi possível ler a senha salva | A senha foi gravada por outro usuário ou computador; edite a conexão e digite-a de novo |
| Não foi possível usar o chaveiro do sistema | No Linux, instale e desbloqueie um chaveiro, como o GNOME Keyring |
| Erros seguidos no PostgreSQL após uma falha | Use Rollback para encerrar a transação com erro |

As limitações de cada banco estão em [Suporte por banco](DATABASE_SUPPORT.md).
