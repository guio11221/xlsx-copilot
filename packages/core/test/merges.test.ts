import { describe, expect, it } from "vitest";
import { compileWorkbook, parseRange, previewWorkbook, type WorkbookSpec } from "../src/index.ts";

const sheet = (extra: object): WorkbookSpec => ({ version: 1, sheets: [{ name: "A", blocks: [], ...extra }] }) as WorkbookSpec;
const problems = (extra: object) => {
  const result = compileWorkbook(sheet(extra));
  return result.ok ? [] : result.problems.map(({ code, path }) => `${code} ${path}`);
};
const table = { id: "t", type: "table", at: "A3", columns: [{ key: "a", header: "A", type: "text" }, { key: "b", header: "B", type: "text" }], rows: [{}] };
const title = { id: "x", type: "text", at: "A1", text: "Título" };

describe("áreas mescladas", () => {
  it("lê intervalos em qualquer ordem e recusa o resto", () => {
    expect(parseRange("C3:A1")).toEqual({ top: 1, left: 1, bottom: 3, right: 3 });
    expect(["A1", "A1:B2:C3", "A0:B1", "A:B", ""].map(parseRange)).toEqual([null, null, null, null, null]);
  });

  it.each<[string, object, string[]]>([
    ["aceita áreas encostadas", { merges: ["A1:B2", "C1:C2", "A3:C3"] }, []],
    ["aceita um título na primeira célula", { blocks: [title], merges: ["A1:D1"] }, []],
    ["aceita estilo em célula escondida", { cells: { B1: { style: { borders: ["right"] } } }, merges: ["A1:B1"] }, []],
    ["recusa uma célula só", { merges: ["A1:A1"] }, ["MERGE_INVALID sheets[0].merges[0]"]],
    ["recusa cantos trocados", { merges: ["B1:A1"] }, ["MERGE_INVALID sheets[0].merges[0]"]],
    ["recusa áreas grandes demais", { merges: ["A1:XFD1048576"] }, ["MERGE_INVALID sheets[0].merges[0]"]],
    ["recusa sobreposição", { merges: ["B2:C9", "A1:A2", "A5:B5"] }, ["MERGE_OVERLAP sheets[0].merges[2]"]],
    ["recusa sobre uma tabela", { blocks: [table], merges: ["A3:B3"] }, ["MERGE_OVERLAP sheets[0].merges[0]"]],
    ["recusa título fora da primeira célula", { blocks: [{ ...title, at: "B1" }], merges: ["A1:B1"] }, ["MERGE_OVERLAP sheets[0].merges[0]"]],
    ["recusa conteúdo escondido", { cells: { A1: { value: 1 }, B1: { value: 2 } }, merges: ["A1:B1"] }, ["MERGE_HIDES_CONTENT sheets[0].cells.B1"]],
    ["recusa linha inválida", { rowHeights: { "1": 20, "01": 20, x: 20 } }, ["ROW_INVALID sheets[0].rowHeights.01", "ROW_INVALID sheets[0].rowHeights.x"]],
  ])("%s", (_name, extra, expected) => expect(problems(extra)).toEqual(expected));

  it("um número mesclado não alarga a primeira coluna", () => {
    const widths = (merges: string[]) => previewWorkbook(sheet({ cells: { A1: { value: 123456789012 } }, merges })).sheets[0]!.columnWidths.get(1);
    expect(widths([])).toBe(14);
    expect(widths(["A1:B1"])).toBeUndefined();
    expect(widths(["A1:A2"])).toBe(14);
  });

  it("as células escondidas contam no limite da API", () => {
    const result = compileWorkbook(sheet({ merges: ["A1:Z100"] }), { maxCells: 1000 });
    expect(result).toMatchObject({ ok: false, problems: [{ code: "DOCUMENT_TOO_LARGE" }] });
  });

  it("confere dez mil áreas sem demorar", () => {
    const merges = Array.from({ length: 10_000 }, (_, index) => `A${index * 2 + 1}:C${index * 2 + 2}`);
    const start = performance.now();
    expect(problems({ merges })).toEqual([]);
    expect(performance.now() - start).toBeLessThan(1000);
  });
});
