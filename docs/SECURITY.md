# Segurança

## Senhas das conexões

| Sistema | Proteção |
|---|---|
| Windows | DPAPI: só o mesmo usuário, no mesmo computador, consegue ler |
| Linux | AES-256, com uma chave aleatória guardada no chaveiro da sessão |
| macOS | AES-256, com uma chave aleatória guardada no Keychain |

- Programas executados com o seu usuário podem pedir a senha ao sistema, como o ExSQL faz.
- A senha permanece na memória enquanto a conexão está aberta.
- Copiar a pasta de dados para outro computador não leva as senhas; será preciso digitá-las de novo.

## O que fica gravado sem criptografia

- Endereços, usuários e nomes de banco das conexões.
- O histórico de comandos. Senhas em formatos conhecidos, como em `CREATE USER`, são ocultadas, mas **outros dados sensíveis do SQL são mantidos**. O histórico pode ser limpo ou desativado nas preferências.
- As cópias dos textos não salvos, até serem salvos ou descartados.
- Os arquivos exportados.

## Quem usou a versão 1.1

A migração não apaga o arquivo antigo, `data\connections.db`, na pasta do programa anterior. As senhas nele usam uma chave fixa, conhecida, e podem ser recuperadas por quem tiver o arquivo. Depois de conferir as conexões na versão nova, apague-o e troque as senhas se ele tiver sido compartilhado.

## Conexão com o servidor

O modo padrão da criptografia pode aceitar uma conexão aberta sem avisar. Em redes não confiáveis, escolha **Exigir e verificar o servidor** onde houver essa opção. Detalhes em [Suporte por banco](DATABASE_SUPPORT.md#criptografia-da-conexão).

## Relatar uma falha

Use **Security > Report a vulnerability** no repositório, se disponível. Caso contrário, abra uma *issue* sem detalhes que permitam explorar a falha e peça um contato privado.
