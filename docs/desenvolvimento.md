# Desenvolvimento

Tudo é TypeScript, em um só repositório. O Node 24 roda os arquivos `.ts` direto, então
os pacotes não têm etapa de build; só a tela do aplicativo passa pelo Vite.

```sh
npm install
npx install-electron   # baixa o Electron, uma vez só
npm run ide            # aplicativo com recarga ao salvar
npm run check          # tipos, lint e testes
```

| Comando | O que faz |
|---|---|
| `npm start` | Monta e abre o aplicativo como ele será instalado |
| `npm run api` | Inicia a API em http://127.0.0.1:3000 |
| `npm run gerar -- exemplos/vendas.json` | Gera `saida/vendas.xlsx` |
| `npm run converter -- pasta` | Converte os arquivos da pasta e das subpastas |
| `npm run instalador` | Gera o instalador em `apps/ide/release` |
| `npm test` | Só os testes. `npx vitest packages/core` roda uma parte |

## Caminho de uma planilha

O aplicativo e a API produzem o mesmo documento, um JSON chamado WorkbookSpec. O `core`
o confere, calcula as fórmulas e entrega as células prontas; o `writer` as grava.

```
projeto ou pedido ──> spec ──> core ──> writer ──> zip ──> .xlsx
                    (forma)  (sentido   (XML)
                              e contas)

.xls .xlsb .xlsx .csv .html ──> reader ──> WorkbookSpec
```

| Pasta | O que tem |
|---|---|
| `apps/ide/electron` | Janela, menu e acesso ao disco |
| `apps/ide/src` | A tela |
| `apps/api` | Servidor HTTP |
| `packages/spec` | Os campos do documento e a conferência da forma |
| `packages/core` | Regras, fórmulas, formatos de número e a compilação em células |
| `packages/writer` | O XML do `.xlsx` |
| `packages/reader` | Leitura dos outros formatos |
| `packages/converter` | `reader`, `core` e `writer` em sequência, com o relatório |
| `packages/zip` | O ZIP que embrulha o `.xlsx` |

Um pacote só importa os que vêm abaixo dele em `apps → converter → writer e reader → core
→ spec`. O lint barra o contrário. Os pacotes rodam também na tela do aplicativo, e por
isso não usam módulos do Node.

O projeto não usa bibliotecas prontas para planilhas, gráficos, validação ou HTTP. React
e Electron são as exceções.

## Convenções

Nomes no código em inglês; comentários, mensagens e commits em português. Um comentário
explica o motivo de algo que surpreenderia quem lê, principalmente quando é
o Excel que se comporta de um jeito estranho.

Um documento com erro não lança exceção. Os problemas são reunidos em uma lista, com o
caminho do campo, para o usuário ver todos de uma vez.

O que o `reader` não consegue trazer precisa ser avisado. Se descartar algo, registre em
`losses.ts`.

## Acrescentar uma função

1. Descreva a função em `packages/core/src/formula/functions.ts`.
2. Calcule em `evaluate.ts`. Se a conta for longa, ela vai para um dos arquivos ao lado,
   como `statistics.ts` ou `text-functions.ts`.
3. Ponha no menu, em `apps/ide/src/editing/function-groups.ts`.
4. Acrescente a linha em [funcoes.md](funcoes.md). Um teste acusa se ela faltar.
5. Teste em `packages/core/test/functions.test.ts`, com erros, células vazias e textos no
   lugar de números.

Confira no Excel ou no LibreOffice antes de decidir o resultado de um caso estranho.

## Publicar uma versão

Aumente `version` em `apps/ide/package.json` e rode `npm install` para atualizar o
`package-lock.json`. Depois de `npm run check` e `npm run instalador`, abra o programa em
`apps/ide/release/win-unpacked`: alguns erros só aparecem no aplicativo empacotado. O
instalador vai em uma release do GitHub com a etiqueta `v` mais o número.

O motivo das escolhas maiores está em [decisoes](decisoes/README.md).
