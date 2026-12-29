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

Usam bancos SQLite temporários e uma pasta de dados própria; nunca a do usuário. Cobrem análise de SQL, transações, scripts, migração, credenciais, seleção de bloco e o fluxo principal da tela.

Não cobrem servidores de banco de dados.
