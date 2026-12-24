import { readFile } from "node:fs/promises";
import { compileDraft, compileWorkbook, EMBEDDED_PATH, parseSpec, type WorkbookSpec } from "@xlsx-copilot/core";
import { createZip, openZip } from "@xlsx-copilot/zip";
import { expect, it } from "vitest";
import { writeXlsx } from "../src/index.ts";

const spec = (input: unknown): WorkbookSpec => {
  const parsed = parseSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.problems));
  return parsed.spec;
};
const sales = spec(JSON.parse(await readFile(new URL("../../../exemplos/vendas.json", import.meta.url), "utf8")));

it("só guarda o documento quando pedem, e ligado à pasta de trabalho", async () => {
  const { workbook } = compileDraft(sales);
  const plain = openZip(await writeXlsx(workbook));
  expect(plain.some(({ path }) => path.startsWith("customXml"))).toBe(false);
  const saved = openZip(await writeXlsx(workbook, { document: sales }));
  expect(saved.at(-1)!.path).toBe(EMBEDDED_PATH);
  const links = await saved.find(({ path }) => path === "xl/_rels/workbook.xml.rels")!.text();
  expect(links).toContain('relationships/customXml" Target="../customXml/item1.xml"');
  // As demais partes, menos a das ligações, são as mesmas de uma exportação.
  for (const { path, crc } of plain) if (!path.endsWith("workbook.xml.rels")) expect(saved.find((entry) => entry.path === path)!.crc).toBe(crc);
});

it("grava um rascunho sem nada que corrompa o arquivo", async () => {
  const cells = { A1: { formula: "Sumiu!A1" }, A2: { formula: 'IFERROR(Sumiu!A1,"x")' }, A3: { value: "a\u0001b" }, A4: { formula: "1+1" }, A5: { formula: "1+" } };
  const broken = spec({ version: 1, sheets: [{ name: "a/b", blocks: [{ id: "x", type: "text", at: "C1", text: "um" }, { id: "y", type: "text", at: "C1", text: "dois" }], cells }, { name: "Planilha1", blocks: [] }, { name: "planilha1", blocks: [] }] });
  expect(compileWorkbook(broken).ok).toBe(false);
  const { workbook, hasProblems } = compileDraft(broken);
  expect(hasProblems).toBe(true);
  const names = workbook.sheets.map(({ name }) => name.toLowerCase());
  expect(new Set(names).size).toBe(3);
  const entries = openZip(await writeXlsx(workbook, { document: broken }));
  const sheet = await entries.find(({ path }) => path === "xl/worksheets/sheet1.xml")!.text();
  expect(sheet).not.toContain("Sumiu");
  expect(sheet).toContain("<f>1+1</f>");
  expect(sheet.match(/r="C1"/g)).toHaveLength(1);
  expect(await entries.find(({ path }) => path === "xl/sharedStrings.xml")!.text()).not.toMatch(/\u0001/);
});

it("o ZIP entrega ao último arquivo o resumo dos anteriores", async () => {
  const zip = openZip(await createZip([{ path: "a", content: "abc" }, { path: "b", content: (before) => JSON.stringify(before) }]));
  expect(JSON.parse(await zip[1]!.text())).toEqual([{ path: "a", size: 3, crc: zip[0]!.crc }]);
});
