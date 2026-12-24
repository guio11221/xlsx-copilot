# 006. Aplicativo com Electron

O editor é um programa de computador, com planilhas gravadas em arquivos no disco. Não há
versão para navegador.

Escolhemos o Electron porque a tela e o motor já eram TypeScript. O Tauri daria um
instalador menor, mas exigiria Rust, e uma tela nativa em .NET pediria reescrever a grade
e o motor. O preço é o tamanho: o Chromium vai junto, e o programa instalado ocupa
algumas centenas de MB.

| Parte | Faz |
|---|---|
| `electron/main.ts` | Cria a janela e é a única que acessa o disco |
| `electron/preload.ts` | Expõe à tela uma lista curta de funções |
| `shared/desktop-api.ts` | Define essas funções |
| `src/` | A tela, sem acesso a arquivos nem ao Node |

## Arquivos

A tela nunca informa um caminho. Quem escolhe o arquivo é o usuário, na janela do Windows
ou entre os recentes, que a tela só conhece por um número. Assim, uma falha na tela não
alcança outros arquivos.

Salvar grava um `.xlsx`. Antes gravava o WorkbookSpec em JSON, e o usuário procurava a
planilha e achava um arquivo que o Excel não abre. Como o Excel não tem onde guardar os
nossos blocos, o documento vai junto, em `customXml/item1.xml`, uma parte que o formato
reserva para isso. Ao lado dele fica um resumo das outras partes: se outro programa mudar
o arquivo, o resumo não bate, o documento guardado é ignorado e a planilha é lida como
qualquer outra. Por isso ele nunca esconde uma mudança feita no Excel.

Um documento com problemas também é salvo, porque ninguém pode ficar impedido de salvar.
`compileDraft` tira das células o que corromperia o arquivo, e o documento guardado
continua completo. Só *Exportar uma cópia* exige que não haja problemas.

A gravação é feita em um arquivo ao lado, que
depois toma o lugar do antigo, para uma queda de energia não corromper nada.

Se o arquivo aberto for inválido, ele não vira o documento atual. Do contrário, Salvar
gravaria por cima dele.

Antes de sair ou trocar de documento, o aplicativo pergunta se deve salvar, mesmo que a
mudança ainda esteja sendo digitada. A pergunta é uma janela nossa, e não a do Windows, para
dizer o que vai acontecer com cada arquivo. Ao abrir, ela só vem depois de o arquivo ser
escolhido: quem desiste na escolha não precisa responder nada.

O documento atual só é trocado quando o outro terminou de abrir. Se a leitura falhar ou for
cancelada, nada se perde.

## Instalador

`npm run instalador` usa o electron-builder. A instalação é só para o usuário atual, o que
dispensa a senha de administrador.

O instalador não é assinado, e por isso o Windows mostra o aviso "O Windows protegeu o
computador". Para evitá-lo é preciso comprar um certificado de assinatura de código.

Também não há atualização automática: uma versão nova é instalada por cima.

No `package.json`, as bibliotecas ficam em `devDependencies` porque já vão embutidas em
`dist`. Em `dependencies`, seriam copiadas em dobro. As portas de desenvolvimento do
Electron vão desligadas, para outro programa não executar código por meio do aplicativo.
