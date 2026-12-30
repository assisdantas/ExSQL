# Como contribuir

1. Abra uma *issue* antes de mudanças grandes.
2. Prepare o ambiente como em [docs/BUILD.md](docs/BUILD.md).
3. Mantenha a lógica nos serviços (`src/core`, `src/infrastructure`, `src/services`); as telas só a utilizam. Veja a [arquitetura](docs/CURRENT_ARCHITECTURE.md).
4. Acrescente um teste que falhe sem a sua mudança.
5. Rode `scripts\build.ps1 -Test` e atualize a documentação afetada.

Ao relatar um defeito, informe a versão do ExSQL, o sistema, o banco e a biblioteca cliente. **Retire senhas, endereços e dados reais** das mensagens e imagens.

Use sempre bancos de teste: a suíte cria e apaga objetos.

As contribuições são recebidas sob a mesma licença do projeto, a GPL 3.0 ou posterior.
