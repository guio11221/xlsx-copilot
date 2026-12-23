# API

Inicie com `npm run api`. Por padrão, ela atende em `http://127.0.0.1:3000`, só
neste computador e sem chave.

| Rota | Faz |
|---|---|
| `POST /v1/workbooks` | Recebe o documento e devolve o `.xlsx` |
| `POST /v1/workbooks/validate` | Devolve `{ valid, problems, truncated }` |
| `POST /v1/convert` | Recebe `.xls`, `.xlsb`, `.csv` e outros e devolve o `.xlsx` |
| `POST /v1/convert/report` | Devolve só o que mudaria na conversão |
| `POST /v1/convert/document` | Devolve a planilha como WorkbookSpec em JSON, com o relatório |
| `GET /v1/schema` | Devolve o formato do documento em JSON Schema |
| `GET /health` | Diz se o servidor está no ar. Não pede chave |

Em `/v1/workbooks`, o corpo é o WorkbookSpec em JSON, o mesmo formato do projeto salvo pelo
aplicativo. O nome do arquivo pode ser informado em `?filename=`.

```sh
curl http://127.0.0.1:3000/v1/workbooks?filename=vendas \
  -H "Content-Type: application/json" --data-binary @exemplos/vendas.json -o vendas.xlsx
```

## Converter arquivos

O corpo é o próprio arquivo, sem formulário. O formato é reconhecido pelo conteúdo.

```sh
curl "http://127.0.0.1:3000/v1/convert?filename=vendas.xls" --data-binary @vendas.xls -o vendas.xlsx
```

O cabeçalho `X-Conversion-Differences` resume o que mudou (`chart=1, comment=3`) ou diz
`none`. O relatório completo traz a mensagem e as primeiras células de cada diferença:

```json
{
  "sheets": ["Vendas"], "cells": 1200, "formulas": 84,
  "differences": [
    { "code": "formulaResult", "count": 2, "message": "2 fórmulas dão aqui um resultado diferente…", "cells": [{ "sheet": "Vendas", "cell": "B2" }] }
  ]
}
```

O `document` de `/v1/convert/document` pode ser alterado e enviado a `/v1/workbooks`.

## Usar um modelo do aplicativo

Monte a planilha no aplicativo, salve, e troque só as linhas antes de enviar. As
fórmulas, os totais e as posições se ajustam.

```js
import { readFile, writeFile } from "node:fs/promises";

const model = JSON.parse(await readFile("exemplos/vendas.json", "utf8"));
const table = model.sheets[0].blocks.find((block) => block.id === "vendas");
table.rows = [{ codigo: "001", produto: "Lápis", data: "2026-12-23", qtd: 100, preco: 1.5 }];

const response = await fetch("http://127.0.0.1:3000/v1/workbooks", {
  method: "POST",
  headers: { "Content-Type": "application/json" },
  body: JSON.stringify(model),
});
if (!response.ok) throw new Error(JSON.stringify(await response.json()));
await writeFile("vendas.xlsx", new Uint8Array(await response.arrayBuffer()));
```

## Células livres e aparência

Fora das tabelas, `cells` grava em qualquer célula, e `columnWidths` define a
largura das colunas. As fórmulas usam nomes de função em inglês e vírgula entre
os argumentos, e podem ler outras abas: `Taxas!B1` ou `'Taxas de maio'!B1`.
A lista de funções aceitas está em `packages/core/src/formula/functions.ts`.
Escreva `XLOOKUP`, sem o prefixo `_xlfn.`, que é acrescentado ao gravar.
Só em `TEXT` o formato é escrito em português, como em `TEXT(A1,"dd/mm/aaaa")`, porque
o Excel o lê no idioma de quem abre o arquivo.

```json
{
  "name": "Resumo",
  "blocks": [],
  "cells": {
    "A1": { "value": "Janeiro", "style": { "bold": true, "fill": "#DDEBF7" } },
    "B1": { "value": 1200, "format": { "type": "currency", "currency": "BRL" } },
    "B2": { "formula": "IF(B1>1000,B1*0.1,0)" }
  },
  "columnWidths": { "A": 24 }
}
```

A aba também aceita:

| Campo | Exemplo | O que faz |
|---|---|---|
| `merges` | `["A1:D1"]` | Mescla cada área. O conteúdo fica na primeira célula; nas outras, é um erro |
| `frozen` | `{ "rows": 1, "cols": 0 }` | Mantém as primeiras linhas e colunas paradas ao rolar |
| `rowHeights` | `{ "1": 30 }` | Altura das linhas, em pontos. Sem ela, acompanha o conteúdo |
| `charts` | veja abaixo | Gráficos do Excel, que continuam editáveis nele |

O campo `style` de uma célula ou coluna aceita `bold`, `italic`, `underline`,
`strike`, `font`, `fontSize`, `color`, `fill`, `align` (`left`, `center`,
`right`), `verticalAlign` (`top`, `middle`, `bottom`), `wrap` e `borders`. A
letra de `font` precisa existir no computador de quem abrir o arquivo.

Para quebrar um texto em várias linhas, use `"style": { "wrap": true }`. Tabelas
não podem ter células mescladas. As células de uma área mesclada contam no
limite de células do documento.

### Formatos

`format`, em uma célula ou coluna de fórmula, e o tipo de uma coluna aceitam `number`,
`currency`, `percent`, `date` e `custom`. O último leva um código de formato do Excel:

```json
"D1": { "value": "08:30", "format": { "type": "custom", "code": "hh:mm" } },
"D2": { "formula": "SUM(D3:D9)", "format": { "type": "custom", "code": "[h]:mm" } },
"D3": { "value": 12.5, "format": { "type": "custom", "code": "#,##0.0\" kg\";[Red]-#,##0.0\" kg\"" } }
```

- O código é sempre escrito em inglês, com `yyyy` e `0.00`. O Excel mostra no idioma de quem abre.
- Com um código de data ou hora, o valor pode ser `14:30`, `14:30:15`, `2026-12-23` ou
  `2026-12-23T14:30`, ou um número em dias: 0,5 é meio-dia. Use `[h]` para totais que passam de 24 horas.
- Um código que o Excel recusaria volta como `FORMAT_INVALID`.

### Gráficos

```json
"charts": [
  {
    "id": "vendas", "type": "column", "at": "E2", "title": "Vendas por mês",
    "categories": "A2:A13",
    "series": [
      { "nameFrom": "B1", "values": "B2:B13" },
      { "name": "Meta", "values": "Metas!B2:B13", "color": "#F47230" }
    ]
  }
]
```

- `type`: `column`, `bar`, `line`, `area`, `pie`, `doughnut` ou `scatter`. Pizza e
  rosca usam só a primeira série. Em `scatter`, `categories` são os valores de X.
- Um intervalo é uma linha só ou uma coluna só, sem `$`. Sem o nome da aba, vale a
  aba do gráfico.
- `at` é a célula do canto. `width` e `height` são em pixels, com padrão de 480 por 288.
- Opcionais: `stack` (`normal`, `percent`), `legend` (`top`, `right`, `bottom`,
  `left`, `none`), `labels`, `categoryTitle`, `valueTitle` e `firstAtBottom`.
- São até 200 gráficos por aba, 32 mil pontos por série e 200 mil por documento.

`GET /v1/schema` lista todos os formatos e estilos aceitos.

## Erros

Todas as falhas têm o formato `{ "error": { "code", "message" } }`. Use o `code`
nos programas; a mensagem pode mudar.

| Status | `code` | Quando |
|---|---|---|
| 400, 415 | `INVALID_REQUEST` | O corpo não é JSON |
| 401 | `UNAUTHORIZED` | Faltou a chave, ou ela está errada |
| 404 | `NOT_FOUND` | O endereço não existe |
| 413 | `TOO_LARGE` | Corpo grande demais ou memória esgotada |
| 422 | `INVALID_FILE` | O arquivo a converter não dá para ler. A mensagem diz por quê |
| 422 | `INVALID_DOCUMENT` | O documento tem problemas, listados em `problems` |
| 503 | `BUSY` | Fila cheia. Tente de novo após `Retry-After` segundos |
| 503 | `TIMEOUT` | A geração demorou demais |
| 500 | `INTERNAL` | Defeito da API. O detalhe fica no log do servidor |

## Configuração

Por variáveis de ambiente:

| Variável | Padrão | O que é |
|---|---|---|
| `HOST` | `127.0.0.1` | Endereço de rede. Outro valor exige `API_KEY` |
| `PORT` | `3000` | Porta |
| `API_KEY` | nenhuma | Chave exigida em `Authorization: Bearer <chave>`, com 16 caracteres ou mais |
| `MAX_CELLS` | `200000` | Células por documento |
| `MAX_BODY_MB` | `10` | Tamanho do corpo |
| `TIMEOUT_SECONDS` | `30` | Tempo por pedido, contando a fila |
| `WORKERS` | `2` | Gerações simultâneas. Cada uma pode usar 1 GB de memória |
| `MAX_QUEUE` | `20` | Pedidos em espera |
