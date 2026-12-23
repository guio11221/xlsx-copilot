import { previewWorkbook, type SheetSpec, type WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { filterOptions, nextCriterion } from "../src/document/visibility.ts";
import { parseArea } from "./sample.ts";

type Partial_<T> = T extends unknown ? Omit<T, "sheet"> : never;
const edit = (sheet: Partial<SheetSpec>, ...commands: Partial_<Command>[]): SheetSpec => {
  const spec: WorkbookSpec = { version: 1, sheets: [{ name: "A", blocks: [], ...sheet }] };
  const edited = commands.reduce<WorkbookSpec>((current, command) => applyCommand(current, { sheet: 0, ...command } as Command), spec);
  expect(previewWorkbook(edited).problems).toEqual([]);
  return edited.sheets[0]!;
};
const LIST: Partial<SheetSpec> = {
  cells: { A1: { value: "Nome" }, B1: { value: "Valor" }, A2: { value: "a" }, B2: { value: 1 }, A3: { value: "b" }, B3: { value: 2 }, A4: { value: "a" }, B4: { value: 3 } },
  filter: { range: "A1:B4", columns: { A: ["a"] } },
};
const TABLE: Partial<SheetSpec> = {
  blocks: [{ id: "t", type: "table", at: "A1", columns: [{ key: "nome", header: "Nome", type: "text" }, { key: "valor", header: "Valor", type: "number" }], rows: [{ nome: "a", valor: 1 }, { nome: "b", valor: 2 }, { nome: "a", valor: 3 }] }],
  filter: { range: "A1:B4", columns: { A: ["a"] } },
};
const skipped = new Set([3]);

describe("linhas e colunas ocultas", () => {
  it("oculta e mostra faixas", () => {
    const sheet = edit({}, { type: "setHidden", axis: "row", from: 3, to: 5, hidden: true }, { type: "setHidden", axis: "col", from: 2, to: 2, hidden: true }, { type: "setHidden", axis: "row", from: 4, to: 4, hidden: false });
    expect(sheet.hidden).toEqual({ rows: ["3", "5"], columns: ["B"] });
    expect(edit(sheet, { type: "setHidden", axis: "row", from: 1, to: 1_048_576, hidden: false }, { type: "setHidden", axis: "col", from: 1, to: 9, hidden: false }).hidden).toBeUndefined();
  });
  it("não esconde tudo", () => {
    expect(() => edit({}, { type: "setHidden", axis: "col", from: 1, to: 16_384, hidden: true })).toThrow("Nem todas as colunas");
  });
  it("acompanham o que é inserido e excluído", () => {
    const hidden = { rows: ["5:6"], columns: ["C"] };
    expect(edit({ hidden }, { type: "insertLines", axis: "row", at: 2, count: 2 }, { type: "insertLines", axis: "col", at: 3, count: 1 }).hidden).toEqual({ rows: ["7:8"], columns: ["D"] });
    expect(edit({ hidden }, { type: "deleteLines", axis: "row", at: 5, count: 1 }, { type: "deleteLines", axis: "col", at: 1, count: 1 }).hidden).toEqual({ rows: ["5"], columns: ["B"] });
  });
});

describe("filtro", () => {
  it("cria, escolhe, limpa e tira", () => {
    const { cells } = LIST as SheetSpec;
    const created = edit({ cells: cells! }, { type: "setFilter", area: parseArea("A1:B4") }, { type: "filterColumn", col: 2, texts: ["1"] });
    expect(created.filter).toEqual({ range: "A1:B4", columns: { B: ["1"] } });
    expect(edit(created, { type: "clearFilter" }).filter).toEqual({ range: "A1:B4", columns: {} });
    expect(edit(created, { type: "setFilter", area: null }).filter).toBeUndefined();
  });

  it("acompanha linhas e colunas da aba", () => {
    expect(edit(LIST, { type: "insertLines", axis: "col", at: 1, count: 1 }).filter).toEqual({ range: "B1:C4", columns: { B: ["a"] } });
    expect(edit(LIST, { type: "insertLines", axis: "row", at: 3, count: 2 }).filter!.range).toBe("A1:B6");
    expect(edit(LIST, { type: "deleteLines", axis: "col", at: 1, count: 1 }).filter).toEqual({ range: "A1:A4", columns: {} });
    expect(edit(LIST, { type: "deleteLines", axis: "row", at: 1, count: 1 }).filter).toBeUndefined();
  });

  it("cresce com o que se digita logo abaixo, menos um total", () => {
    const type = (text: string): Partial_<Command> => ({ type: "writeTexts", at: { row: 5, col: 1 }, texts: [[text]] });
    expect(edit(LIST, type("c")).filter!.range).toBe("A1:B5");
    expect(edit(LIST, type("Total")).filter!.range).toBe("A1:B4");
  });

  it("acompanha a tabela que ele cobre", () => {
    expect(edit(TABLE, { type: "writeTexts", at: { row: 5, col: 1 }, texts: [["c"]] }).filter!.range).toBe("A1:B5");
    expect(edit(TABLE, { type: "insertTableColumn", block: 0, column: 0 }).filter).toEqual({ range: "A1:C4", columns: { B: ["a"] } });
    expect(edit(TABLE, { type: "moveTableColumn", block: 0, column: 0, to: 1 }).filter).toEqual({ range: "A1:B4", columns: { B: ["a"] } });
    expect(edit(TABLE, { type: "deleteTableRows", block: 0, row: 0, count: 2 }).filter!.range).toBe("A1:B2");
    expect(edit(TABLE, { type: "clearContents", area: parseArea("A1:B4") }).filter).toBeUndefined();
    expect(edit(TABLE, { type: "convertToRange", block: 0, cells: [] }).filter!.range).toBe("A1:B4");
  });
});

describe("edições com o filtro ligado", () => {
  it("passam por cima das linhas filtradas", () => {
    const cells = edit(LIST, { type: "clearContents", area: parseArea("A2:B4"), skipped }).cells!;
    expect(Object.keys(cells).sort()).toEqual(["A1", "A3", "B1", "B3"]);
    const styled = edit(LIST, { type: "styleCells", area: parseArea("A2:A4"), change: { bold: true }, skipped }).cells!;
    expect([styled.A2!.style, styled.A3!.style, styled.A4!.style]).toEqual([{ bold: true }, undefined, { bold: true }]);
    const written = edit(LIST, { type: "writeTexts", at: { row: 2, col: 2 }, texts: [["10"], ["30"]], skipped }).cells!;
    expect([written.B2!.value, written.B3!.value, written.B4!.value]).toEqual([10, 2, 30]);
    const deleted = edit(LIST, { type: "deleteLines", axis: "row", at: 2, count: 3, skipped });
    expect(deleted.cells).toEqual({ A1: { value: "Nome" }, B1: { value: "Valor" }, A2: { value: "b" }, B2: { value: 2 } });
  });

  it("não apagam nem pintam o que está escondido em uma tabela", () => {
    const cleared = edit(TABLE, { type: "clearContents", area: parseArea("A1:B4"), skipped }).blocks[0] as { rows: object[] };
    expect(cleared.rows).toEqual([{}, { nome: "b", valor: 2 }, {}]);
    const styled = edit(TABLE, { type: "styleCells", area: parseArea("A2:A4"), change: { bold: true }, skipped });
    expect(Object.keys(styled.cells!)).toEqual(["A2", "A4"]);
  });
});

describe("lista de um filtro", () => {
  const rows = [["Norte", "x"], ["Sul", "y"], ["norte ", "x"], ["", "x"]];
  it("junta os iguais e deixa de fora o que outra coluna já esconde", () => {
    expect(filterOptions(rows, [undefined, undefined], 0)).toEqual([
      { text: "Norte", count: 2, isAccepted: true }, { text: "Sul", count: 1, isAccepted: true }, { text: "", count: 1, isAccepted: true },
    ]);
    expect(filterOptions(rows, [["NORTE"], ["x"]], 0)).toEqual([{ text: "Norte", count: 2, isAccepted: true }, { text: "", count: 1, isAccepted: false }]);
  });
  it("aceitar tudo é não ter critério, e o que não estava na lista é mantido", () => {
    const options = filterOptions(rows, [undefined, undefined], 0);
    expect(nextCriterion(options, new Set(["Norte", "Sul", ""]), undefined)).toBeNull();
    expect(nextCriterion(options, new Set(["Sul"]), undefined)).toEqual(["Sul"]);
    expect(nextCriterion(options, new Set(["Sul"]), ["Leste", "Norte"])).toEqual(["Leste", "Sul"]);
  });
});

describe("bordas", () => {
  const borders = (kind: string, line?: object, cells = {}) => edit({ cells }, { type: "setBorders", area: parseArea("B2:C3"), kind, ...(line && { line }) } as Partial_<Command>).cells ?? {};
  it("desenha só os lados pedidos", () => {
    expect(borders("outer").B2!.style!.borders).toEqual(["top", "left"]);
    expect(borders("inner").B2!.style!.borders).toEqual(["right", "bottom"]);
    expect(Object.keys(borders("left"))).toEqual(["B2", "B3"]);
  });
  it("guarda a espessura e a cor, e volta ao padrão sem elas", () => {
    const thick = borders("top", { style: "thick", color: "#C00000" });
    expect(thick.C2!.style).toEqual({ borders: ["top"], borderLines: { top: { style: "thick", color: "#C00000" } } });
    expect(borders("top", { style: "thin", color: "#000000" }, thick).C2!.style).toEqual({ borders: ["top"] });
  });
  it("tira também a borda que a vizinha desenha no mesmo lugar", () => {
    const cells = { B1: { value: 1, style: { borders: ["bottom", "left"] } }, B2: { style: { borders: ["top"] } } };
    expect(borders("none", undefined, cells)).toEqual({ B1: { value: 1, style: { borders: ["left"] } } });
  });
});
