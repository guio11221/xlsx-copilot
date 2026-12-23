import { readFile } from "node:fs/promises";
import { compileWorkbook } from "@xlsx-copilot/core";
import ExcelJS from "exceljs";
import { beforeAll, describe, expect, it } from "vitest";
import { writeXlsx } from "../src/index.ts";

/** Gera o arquivo e o abre de novo, como faria quem o recebe. */
async function roundTrip(input: unknown): Promise<ExcelJS.Workbook> {
  const result = compileWorkbook(input);
  if (!result.ok) throw new Error(JSON.stringify(result.problems));
  const bytes = await writeXlsx(result.workbook);
  const file = new ExcelJS.Workbook();
  await file.xlsx.load(bytes.buffer as ArrayBuffer);
  return file;
}

describe("exemplo de vendas", () => {
  let sheet: ExcelJS.Worksheet;
  beforeAll(async () => {
    const input = JSON.parse(await readFile(new URL("../../../exemplos/vendas.json", import.meta.url), "utf8"));
    sheet = (await roundTrip(input)).getWorksheet("Vendas")!;
  });

  it("grava fórmulas com o resultado calculado", () => {
    expect(sheet.getCell("G5").value).toMatchObject({ formula: "ROUND(D5*E5*(1-F5),2)", result: 204.12 });
    expect(sheet.getCell("H5").value).toMatchObject({ result: "Alta" });
    expect(sheet.getCell("G7").value).toMatchObject({ formula: "SUM(G4:G6)", result: 645.09 });
  });

  it("aplica os formatos", () => {
    expect(sheet.getCell("E4").numFmt).toBe("[$R$-416] #,##0.00");
    expect(sheet.getCell("F5").numFmt).toBe("0.0%");
    expect(sheet.getCell("A4")).toMatchObject({ value: "00123", numFmt: "@" });
    expect(sheet.getCell("A3").font.bold).toBe(true);
  });

  it("grava a data no dia certo", () => {
    expect((sheet.getCell("C4").value as Date).toISOString()).toBe("2026-12-01T00:00:00.000Z");
  });
});

it("não transforma dados em fórmula", async () => {
  const rows = [{ a: '=HYPERLINK("http://x")' }, { a: "<b>&\"'" }];
  const columns = [{ key: "a", header: "=A1", type: "text" }];
  const file = await roundTrip({ version: 1, sheets: [{ name: "A", blocks: [{ id: "t", type: "table", at: "A1", columns, rows }] }] });
  const sheet = file.getWorksheet("A")!;
  expect([1, 2, 3].map((row) => sheet.getCell(row, 1).value)).toEqual(["=A1", rows[0]!.a, rows[1]!.a]);
});

it("grava resultados falsos, zero e de erro", async () => {
  const formulas = ["1=2", "1/0", "0"];
  const columns = formulas.map((formula, i) => ({ key: `c${i}`, header: "", type: "formula", formula }));
  const file = await roundTrip({ version: 1, sheets: [{ name: "A", blocks: [{ id: "t", type: "table", at: "A1", columns, rows: [{}] }] }] });
  const results = [1, 2, 3].map((col) => file.getWorksheet("A")!.getCell(2, col).result);
  expect(results).toEqual([false, { error: "#DIV/0!" }, 0]);
});

it("grava mesclagem, quebra de texto, altura e painéis congelados", async () => {
  const file = await roundTrip({
    version: 1,
    sheets: [{
      name: "A",
      blocks: [{ id: "t", type: "text", at: "A1", text: "Título" }],
      cells: { A1: { style: { borders: ["right"], align: "center" } }, A3: { value: "a\nb", style: { wrap: true } }, C1: { style: { borders: ["bottom"] } } },
      merges: ["A1:C1"], rowHeights: { "1": 40 }, frozen: { rows: 2 },
    }],
  });
  const sheet = file.getWorksheet("A")!;
  expect(sheet.getCell("C1").master.address).toBe("A1");
  expect(sheet.getCell("A1")).toMatchObject({ value: "Título", alignment: { horizontal: "center" } });
  expect(sheet.getCell("B1").border).toMatchObject({ right: { style: "thin" } });
  expect(Object.keys(sheet.getCell("C1").border)).toEqual(["bottom"]);
  expect(sheet.getCell("A3").alignment.wrapText).toBe(true);
  expect(sheet.getRow(1).height).toBe(40);
  expect(sheet.views[0]).toMatchObject({ state: "frozen", ySplit: 2, xSplit: 0 });
});
