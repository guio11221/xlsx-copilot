import { parseRange, type Area, type WorkbookSpec } from "@xlsx-copilot/core";

export const parseArea = (range: string): Area => parseRange(range)!;

/** Uma tabela em A1:D3, com uma coluna calculada. */
export const SAMPLE: WorkbookSpec = {
  version: 1,
  sheets: [
    {
      name: "Planilha1",
      blocks: [
        {
          id: "tabela",
          type: "table",
          at: "A1",
          columns: [
            { key: "produto", header: "Produto", type: "text" },
            { key: "quantidade", header: "Quantidade", type: "number" },
            { key: "preco", header: "Preço", type: "currency", currency: "BRL" },
            { key: "total", header: "Total", type: "formula", formula: "{quantidade} * {preco}", format: { type: "currency", currency: "BRL" } },
          ],
          rows: [
            { produto: "Caneta", quantidade: 10, preco: 2.5 },
            { produto: "Caderno", quantidade: 12, preco: 18.9 },
          ],
        },
      ],
    },
  ],
};
