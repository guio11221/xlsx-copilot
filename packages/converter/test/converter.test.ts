import { readSpreadsheet } from "@xlsx-copilot/reader";
import { describe, expect, it } from "vitest";
import { ConversionError, convertToDocument, convertToXlsx } from "../src/index.ts";

const encode = (text: string) => new TextEncoder().encode(text);

describe("conversão", () => {
  it("gera um .xlsx que volta igual", async () => {
    const source = encode("código;valor\n00123;R$ 1.234,50\n00124;R$ 3,00");
    const { bytes, report } = await convertToXlsx(source, { name: "Vendas" });
    expect(report).toEqual({ sheets: ["Vendas"], cells: 6, formulas: 0, differences: [] });
    const { spec } = await readSpreadsheet(bytes);
    expect(spec.sheets[0]).toMatchObject({ name: "Vendas", cells: { A2: { value: "00123" }, B2: { value: 1234.5, format: { type: "currency", currency: "BRL" } } } });
    expect((await convertToDocument(source, { name: "Vendas" })).spec.sheets[0]!.name).toBe("Vendas");
  });

  it("aponta o que mudou e onde", async () => {
    const { report } = await convertToXlsx(encode(`a;b\n1;"${"x".repeat(40_000)}"`), { name: "Notas" });
    expect(report.differences).toEqual([{ code: "textCut", count: 1, message: expect.stringContaining("32.767"), cells: [{ sheet: "Notas", cell: "B2" }] }]);
  });

  it("explica por que não converteu", async () => {
    await expect(convertToXlsx(encode(""))).rejects.toThrow(ConversionError);
  });
});
