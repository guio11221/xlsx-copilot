# xlsx-copilot

Editor de planilhas para Windows, no estilo do Excel, e uma API que gera os
mesmos arquivos xlsx. Os dois usam um documento JSON, o WorkbookSpec.

Requer Node 24 ou mais novo.

| Comando | O que faz |
|---|---|
| `npm install` | Instala as dependências |
| `npx install-electron` | Baixa o executável do Electron, uma vez só |
| `npm run ide` | Abre o aplicativo em desenvolvimento |
| `npm start` | Monta e abre o aplicativo como ele será instalado |
| `npm run instalador` | Gera o instalador do Windows em `apps/ide/release` |
| `npm run api` | Inicia a API em http://127.0.0.1:3000 |
| `npm run gerar -- exemplos/vendas.json` | Gera `saida/vendas.xlsx` |
| `npm run converter -- pasta` | Converte `.xls`, `.xlsb` e `.csv` em `.xlsx`, com relatório |
| `npm run check` | Confere tipos, lint e testes |

## Onde fica cada coisa

- `apps/ide/src`: tela do aplicativo
- `apps/ide/electron`: janela, menu e acesso ao disco
- `apps/api`: servidor HTTP ([como usar](docs/api.md))
- `packages/spec`: formato do documento
- `packages/core`: validação, fórmulas e compilação em células
- `packages/writer`: gravação do arquivo
- `packages/reader`: leitura de `.xlsx`, `.xlsb`, `.xls`, CSV e tabelas HTML
- `packages/converter`: de qualquer formato lido para `.xlsx`, com relatório
- `packages/zip`: o arquivo ZIP que embrulha o xlsx
- `docs/decisoes`: por que o projeto é assim

## Convenções

- Nomes no código em inglês; comentários e mensagens em português.
- Comentários explicam o porquê, e não o que a linha já diz.
- Todo limite ou comportamento estranho do Excel é comentado.
