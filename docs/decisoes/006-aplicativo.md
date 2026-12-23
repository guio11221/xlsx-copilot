# 006. A IDE é um aplicativo de computador, com Electron

**Decisão.** A IDE roda em janela própria, com o Electron, e os projetos são
arquivos no disco do usuário. Não há versão para navegador.

**Por quê.** Reaproveita a tela e o motor, que já são TypeScript. O Tauri geraria
um aplicativo menor, mas exigiria Rust. Uma tela nativa em .NET exigiria
reescrever a grade e o motor.

## Divisão

| Parte | Faz |
|---|---|
| `electron/main.ts` | Cria a janela e é o único que acessa o disco |
| `electron/preload.ts` | Expõe à tela uma lista curta de funções |
| `shared/desktop-api.ts` | Define essas funções |
| `src/` | A tela, sem acesso a arquivos nem ao Node |

## Regras

- **A tela nunca informa caminhos.** Quem escolhe o arquivo é o usuário, na
  janela do sistema ou entre os recentes, que a tela só conhece por um número. Uma falha na tela não alcança outros arquivos.
- **O projeto é o próprio WorkbookSpec em JSON**, o mesmo que a API vai receber.
- **A gravação é feita ao lado e depois trocada**, para uma queda de energia não
  corromper o projeto.
- **Um arquivo inválido não vira o atual.** Senão, Salvar gravaria por cima dele.
- **Nada se perde sem perguntar**, nem o que ainda está sendo digitado.

**Consequências.** O aplicativo ocupa algumas centenas de MB, porque leva o
Chromium junto.

## Instalador

`npm run instalador` gera um instalador do Windows com o electron-builder.

- **Instala só para o usuário atual**, sem senha de administrador, e cria
  atalhos na área de trabalho e no menu Iniciar.
- **Não é assinado.** Ao abrir em outro computador, o Windows pode mostrar o
  aviso "O Windows protegeu o computador". Para evitar isso é preciso comprar
  um certificado de assinatura de código.
- **Não há atualização automática.** Uma versão nova é instalada por cima. Antes
  de gerá-la, aumente `version` em `apps/ide/package.json`.
- **As bibliotecas ficam em `devDependencies`** porque já vão embutidas em
  `dist`. Em `dependencies`, seriam copiadas em dobro.
- **As portas de desenvolvimento do Electron vão desligadas**, para outro
  programa não executar código por meio do aplicativo.
