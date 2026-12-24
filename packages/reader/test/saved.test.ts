import { readFile } from "node:fs/promises";
import { compileDraft, parseSpec, type WorkbookSpec } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";
import { createZip, openZip } from "@xlsx-copilot/zip";
import { expect, it } from "vitest";
import { readSavedDocument, readSpreadsheet } from "../src/index.ts";

const save = (spec: WorkbookSpec) => writeXlsx(compileDraft(spec).workbook, { document: spec });
const load = (input: unknown): WorkbookSpec => {
  const parsed = parseSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.problems));
  return parsed.spec;
};
const sales = load(JSON.parse(await readFile(new URL("../../../exemplos/vendas.json", import.meta.url), "utf8")));

/** Regrava o arquivo trocando partes, como outro programa faria. */
async function rewrite(bytes: Uint8Array, change: (path: string, text: string) => string): Promise<Uint8Array> {
  return createZip(await Promise.all(openZip(bytes).map(async ({ path, text }) => ({ path, content: change(path, await text()) }))));
}

it("reabre o que salvou com as tabelas, os totais e os problemas", async () => {
  expect(await readSavedDocument(await save(sales))).toEqual(sales);
  const tricky = load({ version: 1, sheets: [{ name: "A & <B>", blocks: [], cells: { A1: { value: '</documento> & "x" \uffff 😀\r\n' }, A2: { formula: "1+" } } }] });
  expect(await readSavedDocument(await save(tricky))).toEqual(tricky);
});

it("aceita o mesmo conteúdo compactado de novo", async () => {
  expect(await readSavedDocument(await rewrite(await save(sales), (_, text) => text))).toEqual(sales);
});

it("ignora o documento guardado se outro programa mudou uma célula", async () => {
  const changed = await rewrite(await save(sales), (path, text) => (path === "xl/worksheets/sheet1.xml" ? text.replace("204.12", "999") : text));
  expect(await readSavedDocument(changed)).toBeNull();
  // E a parte guardada não atrapalha a leitura comum.
  expect((await readSpreadsheet(changed)).spec.sheets).toHaveLength(sales.sheets.length);
});

it("não reconhece arquivos de fora", async () => {
  expect(await readSavedDocument(await writeXlsx(compileDraft(sales).workbook))).toBeNull();
  expect(await readSavedDocument(new TextEncoder().encode("PK quebrado"))).toBeNull();
  expect(await readSavedDocument(new TextEncoder().encode("a;b"))).toBeNull();
});
