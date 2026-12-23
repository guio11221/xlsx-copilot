import { parseAddress, parseRange, previewWorkbook, type Area, type SheetSpec, type WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { expandToMerges, mergesInside, tileMerges } from "../src/document/merges.ts";
import { SAMPLE } from "./sample.ts";

type Partial_<T> = T extends unknown ? Omit<T, "sheet"> : never;
const at = (address: string) => parseAddress(address)!;
const area = (range: string): Area => parseRange(range.includes(":") ? range : `${range}:${range}`)!;
const make = (sheet: Partial<SheetSpec>): WorkbookSpec => ({ version: 1, sheets: [{ name: "A", blocks: [], ...sheet }] });
/** Aplica os comandos e garante que o resultado continua válido. */
const run = (spec: WorkbookSpec, ...commands: Partial_<Command>[]): SheetSpec => {
  const next = commands.reduce<WorkbookSpec>((current, command) => applyCommand(current, { sheet: 0, ...command } as Command), spec);
  expect(previewWorkbook(next).problems).toEqual([]);
  return next.sheets[0]!;
};
const merge = (range: string, mode: "all" | "center" | "across" = "all"): Partial_<Command> => ({ type: "mergeCells", area: area(range), mode });
const clip = (value: string | null) => ({ cell: value === null ? {} : { value }, text: value ?? "" });

describe("mesclar", () => {
  it("guarda o primeiro conteúdo, limpa os outros e centraliza", () => {
    const sheet = run(make({ cells: { B1: { value: "b", style: { bold: true } }, C1: { value: "c", style: { fill: "#FF0000", borders: ["right"] } } } }), merge("A1:C1", "center"));
    expect(sheet.merges).toEqual(["A1:C1"]);
    expect(sheet.cells).toEqual({ A1: { value: "b", style: { bold: true, align: "center" } }, C1: { style: { borders: ["right"] } } });
  });

  it("através, mescla cada linha", () => {
    const sheet = run(make({ cells: { A1: { value: 1 }, A2: { value: 2 }, B2: { value: 3 } } }), merge("A1:B2", "across"));
    expect(sheet.merges).toEqual(["A1:B1", "A2:B2"]);
    expect(sheet.cells).toEqual({ A1: { value: 1 }, A2: { value: 2 } });
  });

  it("mesclar uma área maior troca as que estavam dentro; desfazer mantém o conteúdo", () => {
    const spec = make({ merges: ["A1:B1", "E1:F1"], cells: { A1: { value: 1 } } });
    expect(run(spec, merge("A1:B2")).merges).toEqual(["E1:F1", "A1:B2"]);
    expect(run(spec, { type: "unmergeCells", area: area("B1") })).toMatchObject({ merges: ["E1:F1"], cells: { A1: { value: 1 } } });
    expect(run(spec, { type: "clearStyles", area: area("A1:F1") }).merges).toBeUndefined();
  });

  it("um título aceita a mesclagem", () => {
    const spec = make({ blocks: [{ id: "t", type: "text", at: "A1", text: "Oi", style: "title" }] });
    expect(run(spec, merge("A1:C1", "center"))).toMatchObject({ merges: ["A1:C1"], cells: { A1: { style: { align: "center" } } } });
    expect(() => run(spec, merge("A1:A1"))).toThrow(/mais de uma/);
  });

  it("recusa tabelas, áreas enormes e tabela sobre mesclagem", () => {
    expect(() => run(SAMPLE, merge("A1:B1"))).toThrow(/tabela/);
    expect(() => run(make({}), merge("A1:A1048576"))).toThrow(/grande demais/);
    expect(() => run(make({ merges: ["A1:B1"] }), { type: "createTable", area: area("A1:B3") })).toThrow(/mescladas/);
  });
});

describe("mesclagens acompanham a planilha", () => {
  const spec = make({ merges: ["B2:C4"], cells: { B2: { value: 1 } }, rowHeights: { 2: 30, 5: 40 }, frozen: { rows: 2, cols: 1 } });
  it.each<[string, Partial_<Command>, Partial<SheetSpec>]>([
    ["linha antes", { type: "insertLines", axis: "row", at: 1, count: 2 }, { merges: ["B4:C6"], rowHeights: { 4: 30, 7: 40 }, frozen: { rows: 4, cols: 1 } }],
    ["linha no meio", { type: "insertLines", axis: "row", at: 3, count: 1 }, { merges: ["B2:C5"], rowHeights: { 2: 30, 6: 40 }, frozen: { rows: 2, cols: 1 } }],
    ["coluna depois", { type: "insertLines", axis: "col", at: 4, count: 1 }, { merges: ["B2:C4"], frozen: { rows: 2, cols: 1 } }],
    ["exclui o meio", { type: "deleteLines", axis: "row", at: 3, count: 1 }, { merges: ["B2:C3"], rowHeights: { 2: 30, 4: 40 } }],
    ["exclui uma coluna", { type: "deleteLines", axis: "col", at: 3, count: 1 }, { merges: ["B2:B4"] }],
    ["exclui o começo", { type: "deleteLines", axis: "row", at: 1, count: 2 }, { merges: ["B1:C2"], rowHeights: { 3: 40 }, frozen: { rows: 0, cols: 1 } }],
    ["exclui tudo", { type: "deleteLines", axis: "row", at: 2, count: 3 }, { merges: undefined, rowHeights: { 2: 40 } } as unknown as Partial<SheetSpec>],
  ])("%s", (_name, command, expected) => {
    const sheet = run(spec, command);
    for (const [key, value] of Object.entries(expected)) expect(sheet[key as "merges"], key).toEqual(value);
  });

  it("linhas de tabela movem as mesclagens de baixo, sem cortar nenhuma", () => {
    const table = SAMPLE.sheets[0]!;
    const insert = { type: "insertTableRows", block: 0, row: 1, count: 1 } as const;
    expect(run(make({ ...table, merges: ["A6:D6", "F1:G9"] }), insert).merges).toEqual(["A7:D7", "F1:G9"]);
    expect(run(make({ ...table, merges: ["A6:D6"] }), { type: "deleteTableRows", block: 0, row: 0, count: 1 }).merges).toEqual(["A5:D5"]);
    expect(() => run(make({ ...table, merges: ["C6:F6"] }), insert)).toThrow(/no caminho/);
    // Digitar abaixo da tabela não invade uma área mesclada.
    expect(run(make({ ...table, merges: ["A4:B4"] }), { type: "writeTexts", at: at("A4"), texts: [["Lápis"]] })).toMatchObject({ merges: ["A4:B4"], cells: { A4: { value: "Lápis" } } });
  });
});

describe("colar com mesclagens", () => {
  const spec = make({ merges: ["A1:B1"], cells: { A1: { value: "x" } } });
  const cells = [[clip("x"), clip(null)]];
  const merges = mergesInside([area("A1:B1")], area("A1:B1"));

  it("copiar repete a mesclagem e recortar a leva", () => {
    expect(run(spec, { type: "writeClip", at: at("D3"), cells, merges }).merges).toEqual(["A1:B1", "D3:E3"]);
    const moved = run(spec, { type: "writeClip", at: at("B1"), cells, merges, movedFrom: { sheet: 0, area: area("A1:B1") } });
    expect(moved).toMatchObject({ merges: ["B1:C1"], cells: { B1: { value: "x" } } });
    expect(moved.cells).not.toHaveProperty("A1");
  });

  it("colar por cima desfaz a mesclagem inteira, mas não corta uma", () => {
    expect(run(spec, { type: "writeClip", at: at("A1"), cells: [[clip("1"), clip("2")]], merges: [] })).toMatchObject({ cells: { A1: { value: "1" }, B1: { value: "2" } } });
    expect(() => run(spec, { type: "writeClip", at: at("B1"), cells: [[clip("1")]], merges: [] })).toThrow(/pedaço/);
    expect(() => run(spec, { type: "writeTexts", at: at("A1"), texts: [["1", "2"]] })).toThrow(/dentro de uma área mesclada/);
    expect(run(spec, { type: "writeTexts", at: at("A1"), texts: [["1", ""]] }).cells).toEqual({ A1: { value: 1 } });
  });

  it("repete e expande áreas", () => {
    expect(tileMerges(merges, 1, 2, 3, 2)).toEqual([0, 1, 2].map((row) => ({ top: row, bottom: row, left: 0, right: 1 })));
    expect(expandToMerges(area("B1:B1"), [area("A1:B2"), area("C2:D2"), area("A3:B3")])).toEqual(area("A1:B2"));
    expect(expandToMerges(area("B1:C1"), [area("A1:B2"), area("C1:D5")])).toEqual(area("A1:D5"));
  });
});

describe("aparência", () => {
  it("uma quebra de linha digitada liga a quebra de texto", () => {
    expect(run(make({}), { type: "writeTexts", at: at("A1"), texts: [["a\nb"]] }).cells).toEqual({ A1: { value: "a\nb", style: { wrap: true } } });
    expect(run(SAMPLE, { type: "writeTexts", at: at("A2"), texts: [["a\nb"]] }).cells).toEqual({ A2: { style: { wrap: true } } });
  });

  it("congela, descongela e muda alturas", () => {
    const frozen = run(make({}), { type: "setFrozen", rows: 1, cols: 0 });
    expect(frozen.frozen).toEqual({ rows: 1, cols: 0 });
    const same = make(frozen);
    expect(applyCommand(same, { type: "setFrozen", sheet: 0, rows: 1, cols: 0 })).toBe(same);
    expect(run(same, { type: "setFrozen", rows: 0, cols: 0 })).not.toHaveProperty("frozen");
    expect(run(make({}), { type: "setRowHeights", rows: [2, 3], height: 500 }).rowHeights).toEqual({ 2: 409, 3: 409 });
    expect(run(make({ rowHeights: { 2: 20 } }), { type: "setRowHeights", rows: [2], height: null })).not.toHaveProperty("rowHeights");
  });

  it("cola dez mil linhas em uma aba com muitas mesclagens sem demorar", () => {
    const merges = Array.from({ length: 5000 }, (_, index) => `C${index + 1}:D${index + 1}`);
    const start = performance.now();
    run(make({ merges }), { type: "writeTexts", at: at("A1"), texts: Array.from({ length: 10_000 }, (_, index) => [String(index), "x"]) });
    expect(performance.now() - start).toBeLessThan(1500);
  });
});
