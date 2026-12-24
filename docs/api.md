# API

Inicie com `npm run api`. Sem configuração, ela atende em `http://127.0.0.1:3000`, só para
programas deste computador e sem chave. Para abrir na rede, veja [Configuração](#configuração).

| Rota | Faz |
|---|---|
| `POST /v1/workbooks` | Recebe o documento e devolve o `.xlsx` |
| `POST /v1/workbooks/validate` | Devolve `{ valid, problems, truncated }` |
| `POST /v1/convert` | Recebe `.xls`, `.xlsb`, `.csv` e outros e devolve o `.xlsx` |
| `POST /v1/convert/report` | Devolve só o que mudaria na conversão |
| `POST /v1/convert/document` | Devolve a planilha como WorkbookSpec em JSON, com o relatório |
| `GET /v1/schema` | Devolve o formato do documento em JSON Schema |
| `GET /health` | Diz se o servidor está no ar. Não pede chave |

## Gerar uma planilha

O corpo é o [documento](documento.md) em JSON, igual ao modelo que o aplicativo exporta. O
nome do arquivo devolvido pode ir em `?filename=`.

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

Para mexer na planilha antes de gerar o `.xlsx`, peça `/v1/convert/document`, altere o
`document` da resposta e envie-o a `/v1/workbooks`.

## Usar um modelo do aplicativo

Monte a planilha no aplicativo e use *Exportar uma cópia*, com o tipo "Modelo para a API". No seu sistema, troque só as linhas da
tabela antes de enviar: as fórmulas, os totais e o que vem embaixo se ajustam à
quantidade nova.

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

## Erros

Uma falha vem como `{ "error": { "code", "message" } }`. Programe com base no `code`,
porque o texto da mensagem pode mudar de uma versão para outra.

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

A API lê estas variáveis de ambiente:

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

Não há HTTPS nem limite de pedidos por cliente. Para atender pela internet, coloque um
proxy na frente, como Caddy ou nginx.
