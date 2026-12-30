# Matriz de testes

Resultados de 29 e 30/12/2026, no Windows 11, com Lazarus 4.8 e FPC 3.2.2. Os nomes na coluna Teste são os dos testes em `tests/`. Como executá-los está em [BUILD.md](BUILD.md).

## Resumo

| Conjunto | 64 bits | 32 bits |
|---|---|---|
| Testes locais (127) | Aprovado | Aprovado |
| Telas (46 dos 127), tema escuro | Aprovado | Aprovado |
| Vazamentos de memória nos testes | Nenhum | Nenhum |

## Linux, macOS e pacotes

| Item | Resultado |
|---|---|
| 126 testes locais no Debian 13, 64 bits, com Lazarus 4.0 e GTK 2 | Aprovado; o outro teste é exclusivo do Windows |
| PostgreSQL 17 no Debian 13 (17 testes) | Aprovado |
| Pacote `.deb` no Debian 13 e no Ubuntu 24.04: instalar, abrir, fechar e remover | Aprovado |
| Instaladores do Windows, 64 e 32 bits: instalar, abrir e desinstalar | Aprovado, sem administrador |
| Atualizar da 1.1.0 para a 1.2.0 com o programa aberto, 64 bits | Aprovado |
| 126 testes locais no macOS 26, Apple Silicon, com Lazarus 4.8 e FPC 3.2.4 | Aprovado; o outro teste é exclusivo do Windows |
| PostgreSQL 17 no macOS 26 (17 testes) | Aprovado |
| Pacote `.dmg` no macOS 26: instalar, abrir e fechar | Aprovado, sem passar pelo bloqueio de aplicativo baixado da internet |
| Memória nos testes de tela do macOS | 174 blocos (26 KB) não liberados, de origem não identificada |
| Uso diário no macOS, Macs com Intel e outros bancos no macOS | Não testado |

## Por banco

Resultados no Windows.

| Banco | Testes | 64 bits | 32 bits |
|---|---|---|---|
| SQLite | Locais | Aprovado | Aprovado |
| PostgreSQL 17 | 18 | Aprovado | Não testado: falta a biblioteca cliente |
| MySQL 8.0 | 18 | Aprovado | Não testado: falta a biblioteca cliente |
| MariaDB 11 | 18 | Aprovado | Não testado: falta a biblioteca cliente |
| Firebird 5 | 17 | Aprovado | Não testado: a biblioteca disponível é antiga demais |
| SQL Server 2022 | 17 | Aprovado | Aprovado |
| ODBC, Microsoft Access | 10 | Aprovado | Aprovado |
| ODBC, SQL Server com `Encrypt=yes` | 10 | Aprovado | Aprovado |
| Oracle 19c | Só leitura | Aprovado | Aprovado |

No Oracle foram conferidos conexão, tipos, explorador e geração de DDL. Os testes automáticos desse banco criam objetos e não foram executados.

## Fluxos principais

| Fluxo | Teste | Resultado |
|---|---|---|
| Iniciar e encerrar | Programa aberto e fechado nos dois temas | Aprovado |
| Criar conexão | `FormularioGravaCriptografia` | Aprovado |
| Editar, duplicar e excluir conexão | `CriaEditaDuplicaEExcluiConexao` | Aprovado |
| Testar conexão | `FormularioTestaConexao` | Aprovado |
| Reconectar | `ReconectaAbaSuspensa`, `RecusaSenhaErradaERecupera` | Aprovado |
| SELECT, INSERT, UPDATE e DELETE | `ExecutaEPreservaTipos`, `ExportaEReimporta` | Aprovado |
| COMMIT e ROLLBACK | `ControlaTransacao`, `PreservaOrdenaEAvisaAoFechar` | Aprovado |
| Cancelar consulta | `CancelaExecucao`, `CancelaConsulta` | Aprovado onde há suporte |
| Várias instruções | `ScriptComVariosResultados`, `CriaRotinaPorScript` | Aprovado |
| Abas simultâneas | `AbasExecutamAoMesmoTempo`, `SessoesIndependentes` | Aprovado |
| Histórico | `RegistraNoHistorico`, `ReexecutaDoHistorico` | Aprovado |
| Exportar | `ExportaPelaAba`, `ExportaEReimporta` | Aprovado |
| Importar dados | — | Não existe; só é possível executar um script SQL |
| Tratar erros | `ErroMostraLinhaEPreservaPendencias`, `FalhaDeConexaoAvisa`, `RegistraErro` | Aprovado |
| Encerrar com operações pendentes | `FecharDuranteExecucaoAvisa`, `PreservaOrdenaEAvisaAoFechar` | Aprovado |
| Recuperar após falha | `RecuperaDocumento` | Aprovado |

## Defeitos encontrados

| Defeito | Situação |
|---|---|
| Janela gravada em um monitor que não existe mais abria fora da tela | Corrigido; `JanelaForaDaTelaVolta` |

## Não testado

- Gravação, transações e recriação pelo DDL no Oracle.
- Windows 10 e outras versões do Windows, e telas com escala diferente de 100%.
- Linux em um computador real, com Wayland ou em ARM, e os demais bancos no Linux.
- Instalação no Windows para todos os usuários, como administrador.
- A janela de escolha de fonte, que é do Windows. O teste cobre a aplicação e a gravação da fonte.
- Criptografia no Oracle por `sqlnet.ora` ou `TCPS`.
