import { parseAddress, previewWorkbook, type Area, type FreeCell, type TableBlock, type WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { fillCells } from "../src/document/fill.ts";
import { INITIAL_DOCUMENT } from "../src/document/initial.ts";
import { parseFreeInput, toFreeEditText } from "../src/document/input.ts";
import { toClip, type ClipCell } from "../src/document/clip.ts";
import { parseTsv, toTsv } from "../src/document/tsv.ts";
import { SAMPLE } from "./sample.ts";

const at = (address: string) => parseAddress(address)!;
const area = (range: string): Area => {
  const [from, to] = range.split(":").map((address) => at(address)) as [ReturnType<typeof at>, ReturnType<typeof at> | undefined];
  return { top: from.row, left: from.col, bottom: (to ?? from).row, right: (to ?? from).col };
};
type Partial_<T> = T extends unknown ? Omit<T, "sheet"> : never;
const run = (spec: WorkbookSpec, ...commands: Partial_<Command>[]) => commands.reduce<WorkbookSpec>((current, command) => applyCommand(current, { sheet: 0, ...command } as Command), spec);
const type = (address: string, ...rows: string[][]): Partial_<Command> => ({ type: "writeTexts", at: at(address), texts: rows });

const cellsOf = (spec: WorkbookSpec) => spec.sheets[0]!.cells ?? {};
const tableOf = (spec: WorkbookSpec) => spec.sheets[0]!.blocks[0] as TableBlock;
/** O que aparece em uma célula, seja de onde for. */
const shown = (spec: WorkbookSpec, address: string) => {
  const { row, col } = at(address);
  return previewWorkbook(spec).sheets[0]!.cells.find((cell) => cell.row === row && cell.col === col)?.value ?? null;
};
const formulaAt = (spec: WorkbookSpec, address: string) => cellsOf(spec)[address]?.formula;
const problems = (spec: WorkbookSpec) => previewWorkbook(spec).problems.map(({ code, path }) => `${code} ${path}`);
const copy = (spec: WorkbookSpec, range: string): ClipCell[][] => {
  const { cells } = previewWorkbook(spec).sheets[0]!;
  const { top, left, bottom, right } = area(range);
  return Array.from({ length: bottom - top + 1 }, (_, r) =>
    Array.from({ length: right - left + 1 }, (_, c) => toClip(cells.find(({ row, col }) => row === top + r && col === left + c))),
  );
};

describe("digitar em célula livre", () => {
  it.each<[string, FreeCell]>([
    ["10", { value: 10 }],
    ["1.234,5", { value: 1234.5 }],
    ["R$ 5", { value: 5, format: { type: "currency", currency: "BRL" } }],
    ["10%", { value: 0.1, format: { type: "percent", decimals: 0 } }],
    ["23/12/2026", { value: "2026-12-23", format: { type: "date" } }],
    ["31/02/2026", { value: "31/02/2026" }],
    ["00123", { value: "00123" }],
    ["12345678901234567", { value: "12345678901234567" }],
    ["0,5", { value: 0.5 }],
    ["0", { value: 0 }],
    ["verdadeiro", { value: true }],
    ["=SOMA(A1:A2;1,5)", { formula: "SUM(A1:A2,1.5)" }],
    ["'=a", { value: "=a" }],
    ["=", { value: "=" }],
    ["", {}],
  ])("%s", (text, cell) => {
    expect(parseFreeInput(text, undefined)).toEqual(cell);
    expect(parseFreeInput(toFreeEditText(cell), cell)).toEqual(cell);
  });

  it("mantém o formato e o estilo ao trocar o valor", () => {
    const current: FreeCell = { value: 1, format: { type: "percent" }, style: { bold: true } };
    expect(parseFreeInput("20", current)).toEqual({ value: 0.2, format: { type: "percent" }, style: { bold: true } });
    expect(parseFreeInput("7", { value: "2026-01-01", format: { type: "date" } })).toEqual({ value: 7 });
  });
});

describe("digitar em tabela", () => {
  it("grava conforme a coluna e muda o título", () => {
    const spec = run(SAMPLE, type("B2", ["7"]), type("C1", ["Valor"]));
    expect(shown(spec, "D2")).toBe(17.5);
    expect(tableOf(spec).columns[2]).toMatchObject({ header: "Valor", key: "valor" });
  });

  it("logo abaixo cria uma linha, e os totais do lado crescem junto", () => {
    const spec = run(SAMPLE, type("G1", ["=SOMA(B2:B3)"]), type("A4", ["Lápis", "5"], ["Cola", "3"]));
    expect(tableOf(spec).rows).toHaveLength(4);
    expect(formulaAt(spec, "G1")).toBe("SUM(B2:B5)");
    expect(shown(spec, "G1")).toBe(30);
  });

  it("um total, uma fórmula ou um valor que não serve ficam fora da tabela", () => {
    const spec = run(SAMPLE, type("A4", ["Total"]), type("D4", ["=SOMA(D2:D3)"]), type("B4", ["obs"]));
    expect(tableOf(spec).rows).toHaveLength(2);
    expect(shown(spec, "D4")).toBeCloseTo(251.8);
    expect(problems(spec)).toEqual([]);
  });

  it("a fórmula vale para a coluna toda", () => {
    const spec = run(SAMPLE, type("D3", ["=B3*C3*2"]));
    expect(tableOf(spec).columns[3]).toMatchObject({ formula: "{quantidade}*{preco}*2" });
    expect(shown(spec, "D2")).toBe(50);
    expect(() => run(SAMPLE, type("D3", ["=B2*C3"]))).toThrow(/mesma linha/);
    expect(() => run(SAMPLE, type("D3", ["5"]))).toThrow(/calculada/);
    expect(() => run(SAMPLE, type("B2", ["=C2"]))).toThrow(/já tem valores/);
  });

  it("colar pula a coluna calculada e continua fora da tabela", () => {
    const spec = run(SAMPLE, type("C2", ["1", "9", "livre"]));
    expect(tableOf(spec).rows[0]).toMatchObject({ preco: 1 });
    expect(cellsOf(spec)).toEqual({ E2: { value: "livre" } });
  });

  it("não altera o documento original", () => {
    const before = structuredClone(SAMPLE);
    run(SAMPLE, type("A2", ["x"], ["y"], ["z"]), { type: "clearContents", area: area("A1:B2") }, { type: "insertLines", axis: "row", at: 2, count: 1 });
    expect(SAMPLE).toEqual(before);
  });
});

describe("linhas e colunas", () => {
  const base = run(SAMPLE, type("F1", ["=SOMA(D2:D3)", "=B3"]), type("A6", ["nota"]));

  it("inserir no meio da tabela abre uma linha nela", () => {
    const spec = run(base, { type: "insertLines", axis: "row", at: 3, count: 2 });
    expect(tableOf(spec).rows).toHaveLength(4);
    expect([formulaAt(spec, "F1"), formulaAt(spec, "G1"), shown(spec, "A8")]).toEqual(["SUM(D2:D5)", "B5", "nota"]);
    expect(problems(spec)).toEqual([]);
  });

  it("inserir e excluir se anulam", () => {
    for (const axis of ["row", "col"] as const) {
      const back = run(base, { type: "insertLines", axis, at: 1, count: 3 }, { type: "deleteLines", axis, at: 1, count: 3 });
      expect(back).toEqual(base);
    }
  });

  it("excluir uma coluna da tabela", () => {
    const spec = run(base, { type: "setColumnWidths", cols: [2, 5], width: 30 }, { type: "deleteLines", axis: "col", at: 1, count: 1 });
    expect(tableOf(spec).columns).toHaveLength(3);
    expect(formulaAt(spec, "E1")).toBe("SUM(C2:C3)");
    expect(spec.sheets[0]!.columnWidths).toEqual({ A: 30, D: 30 });
  });

  it("excluir a tabela inteira, mas nunca só o título", () => {
    const spec = run(base, { type: "deleteLines", axis: "row", at: 1, count: 3 });
    expect([spec.sheets[0]!.blocks, shown(spec, "A3")]).toEqual([[], "nota"]);
    expect(() => run(base, { type: "deleteLines", axis: "row", at: 1, count: 1 })).toThrow(/título/);
    expect(() => run(base, { type: "deleteLines", axis: "row", at: 2, count: 2 })).toThrow(/sem linhas/);
  });

  it("linhas só da tabela empurram apenas o que está abaixo dela", () => {
    const spec = run(base, type("F6", ["ao lado"]), { type: "insertTableRows", block: 0, row: 2, count: 1 });
    expect([shown(spec, "A7"), shown(spec, "F6"), formulaAt(spec, "F1")]).toEqual(["nota", "ao lado", "SUM(D2:D4)"]);
    const back = run(spec, { type: "deleteTableRows", block: 0, row: 2, count: 1 });
    expect([shown(back, "A6"), formulaAt(back, "F1")]).toEqual(["nota", "SUM(D2:D3)"]);
  });
});

describe("recortar e copiar", () => {
  it("recortar leva junto as fórmulas que apontavam para lá", () => {
    const start = run(INITIAL_DOCUMENT, type("A1", ["1"], ["2"], ["=A1+A2"]));
    const spec = run(start, { type: "writeClip", at: at("C1"), cells: copy(start, "A1:A2"), movedFrom: { sheet: 0, area: area("A1:A2") } });
    expect(cellsOf(spec)).toEqual({ C1: { value: 1 }, C2: { value: 2 }, A3: { formula: "C1+C2" } });
  });

  it("da tabela para fora vão o valor, a fórmula e o formato", () => {
    const spec = run(SAMPLE, { type: "writeClip", at: at("G9"), cells: copy(SAMPLE, "C2:D2") });
    expect(cellsOf(spec)).toEqual({
      G9: { value: 2.5, format: { type: "currency", currency: "BRL" } },
      H9: { formula: "B2*C2", format: { type: "currency", currency: "BRL" } },
    });
  });

  it("lê e escreve o texto do Excel", () => {
    const rows = [["a", 'com "aspas"\ne quebra'], ["", "x\ty"], ["fim", ""]];
    expect(parseTsv(`${toTsv(rows)}\r\n`)).toEqual(rows);
    expect(parseTsv("só")).toEqual([["só"]]);
  });
});

describe("aparência", () => {
  it("uma célula da tabela muda sozinha, e a coluna inteira guarda o estilo nela", () => {
    const one = run(SAMPLE, { type: "styleCells", area: area("B2"), change: { bold: true } });
    expect(cellsOf(one)).toEqual({ B2: { style: { bold: true } } });
    const column = run(one, { type: "styleCells", area: area("B2:B3"), change: { bold: false, italic: true } });
    expect(tableOf(column).columns[1]).toMatchObject({ style: { bold: false, italic: true } });
    expect(problems(column)).toEqual([]);
    expect(cellsOf(run(column, { type: "clearStyles", area: area("A1:D9") }))).toEqual({});
  });

  it("formatos convertem datas e recusam o que não serve", () => {
    const start = run(INITIAL_DOCUMENT, type("A1", ["46379", "texto"]));
    const dates = run(start, { type: "formatCells", area: area("A1:B1"), format: { type: "date" } });
    expect(cellsOf(dates)).toEqual({ A1: { value: "2026-12-23", format: { type: "date" } }, B1: { value: "texto" } });
    expect(cellsOf(run(dates, { type: "formatCells", area: area("A1:B1"), format: null }))).toEqual(cellsOf(start));
    expect(() => run(SAMPLE, { type: "formatCells", area: area("A2"), format: { type: "percent" } })).toThrow(/Produto/);
  });

  it("bordas externas e nenhuma", () => {
    const spec = run(INITIAL_DOCUMENT, { type: "setBorders", area: area("A1:B2"), kind: "outer" });
    expect(cellsOf(spec).A1?.style?.borders).toEqual(["top", "left"]);
    expect(cellsOf(run(spec, { type: "setBorders", area: area("A1:B2"), kind: "none" }))).toEqual({});
  });
});

describe("tabelas", () => {
  const range = run(INITIAL_DOCUMENT, type("B2", ["Item", "Qtd", "Preço", "Total"], ["a", "2", "R$ 3", "=C3*D3"], ["b", "4", "R$ 5", "=C4*D4"]));

  it("cria a partir de um intervalo e volta", () => {
    const spec = run(range, { type: "createTable", area: area("B2:E4") });
    expect(tableOf(spec).columns.map(({ type }) => type)).toEqual(["text", "number", "currency", "formula"]);
    expect([cellsOf(spec), shown(spec, "E4"), problems(spec)]).toEqual([{}, 20, []]);
    const cells = copy(spec, "B2:E4").flatMap((line, r) => line.map((clip, c) => ({ row: 2 + r, col: 2 + c, ...clip, header: r === 0 })));
    const back = run(spec, { type: "convertToRange", block: 0, cells });
    expect([back.sheets[0]!.blocks, shown(back, "E4"), formulaAt(back, "E3")]).toEqual([[], 20, "C3*D3"]);
  });

  it("sem títulos, cria uma linha para eles", () => {
    const spec = run(INITIAL_DOCUMENT, type("A1", ["1"], ["2"]), type("A5", ["=SOMA(A1:A2)"]), { type: "createTable", area: area("A1:A2") });
    expect([shown(spec, "A1"), shown(spec, "A3"), shown(spec, "A6")]).toEqual(["Coluna 1", 2, 3]);
  });

  it("linha de totais liga e desliga, empurrando o que está abaixo", () => {
    const start = run(SAMPLE, type("A4", ["=1+1"]));
    const spec = run(start, { type: "toggleTotals", block: 0 });
    expect([shown(spec, "A4"), shown(spec, "B4"), shown(spec, "A5"), problems(spec)]).toEqual(["Total", 22, 2, []]);
    expect(run(spec, { type: "toggleTotals", block: 0 })).toEqual(start);
    // Digitar abaixo dos totais não entra na tabela, mas uma linha nova entra antes deles.
    const grown = run(spec, { type: "insertTableRows", block: 0, row: 2, count: 1 });
    expect([shown(grown, "A5"), shown(grown, "A6"), problems(grown)]).toEqual(["Total", 2, []]);
  });

  it("apagar tudo exclui a tabela, e apagar uma parte não", () => {
    expect(run(SAMPLE, { type: "clearContents", area: area("A1:D3") }).sheets[0]!.blocks).toEqual([]);
    expect(tableOf(run(SAMPLE, { type: "clearContents", area: area("A2:B2") })).rows[0]).toEqual({ preco: 2.5 });
  });

  it("a aparência acompanha a coluna movida", () => {
    const spec = run(SAMPLE, { type: "styleCells", area: area("A2"), change: { bold: true } }, { type: "moveTableColumn", block: 0, column: 0, to: 2 });
    expect(cellsOf(spec)).toEqual({ C2: { style: { bold: true } } });
    expect(tableOf(spec).columns.map(({ key }) => key)).toEqual(["quantidade", "preco", "produto", "total"]);
  });
});

describe("preencher", () => {
  const clip = (...texts: string[]): ClipCell[][] => texts.map((text) => [{ cell: parseFreeInput(text, undefined), text }]);
  const down = (...texts: string[]) =>
    fillCells(clip(...texts), { top: 1, left: 1, bottom: texts.length, right: 1 }, { top: texts.length + 1, left: 1, bottom: texts.length + 3, right: 1 }).map(([cell]) => cell!.text);

  it.each([
    [["5"], ["5", "5", "5"]],
    [["1", "3"], ["5", "7", "9"]],
    [["1", "2", "4"], ["1", "2", "4"]],
    [["30/12/2026"], ["31/12/2026", "01/01/2027", "02/01/2027"]],
    [["NF 009"], ["NF 010", "NF 011", "NF 012"]],
    [["a", "b"], ["a", "b", "a"]],
  ])("%j", (source, expected) => {
    expect(down(...source)).toEqual(expected);
  });

  it("ajusta fórmulas, também para cima", () => {
    const source = clip("=A5*$B$1");
    const [[cell]] = fillCells(source, area("C5"), area("C4")) as [[ClipCell]];
    expect(cell.cell.formula).toBe("A4*$B$1");
  });
});

describe("tabela cresce para o lado", () => {
  it("um título à direita cria uma coluna, e o primeiro valor define o tipo", () => {
    const spec = run(SAMPLE, type("E1", ["Estoque"]), type("E2", ["7"]), type("F1", ["Validade"]), type("F3", ["01/02/2027"]));
    expect(tableOf(spec).columns.slice(4).map(({ header, type }) => [header, type])).toEqual([["Estoque", "number"], ["Validade", "date"]]);
    expect(shown(spec, "E2")).toBe(7);
    expect(problems(spec)).toEqual([]);
  });

  it("aceita uma fórmula na coluna nova, que vale para todas as linhas", () => {
    const spec = run(SAMPLE, type("E1", ["Dobro"]), type("E2", ["=B2*2"]));
    expect([shown(spec, "E2"), shown(spec, "E3")]).toEqual([20, 24]);
  });

  it("não muda o tipo de uma coluna que já tem textos nem engole o que está ao lado", () => {
    expect(tableOf(run(SAMPLE, type("A4", ["123"]))).columns[0]!.type).toBe("text");
    const beside = run(SAMPLE, type("E3", ["nota"]), type("E1", ["Título"]));
    expect(tableOf(beside).columns).toHaveLength(4);
  });
});

describe("classificar", () => {
  it("leva a aparência de cada célula junto com a linha", () => {
    const styled = run(SAMPLE, { type: "styleCells", area: area("A2"), change: { bold: true } });
    const spec = run(styled, { type: "reorderTableRows", block: 0, order: [1, 0] });
    expect([shown(spec, "A2"), shown(spec, "A3")]).toEqual(["Caderno", "Caneta"]);
    expect(cellsOf(spec)).toEqual({ A3: { style: { bold: true } } });
  });
});

describe("continuar nomes", () => {
  const fill = (values: string[], count: number) => {
    const source = values.map((value) => [{ cell: { value }, text: value }]);
    const from = { top: 1, left: 1, right: 1, bottom: values.length };
    return fillCells(source, from, { ...from, top: values.length + 1, bottom: values.length + count }).map(([clip]) => clip!.cell.value);
  };
  it.each([
    [["Novembro"], ["Dezembro", "Janeiro"]],
    [["jan", "mar"], ["mai", "jul"]],
    [["SEXTA"], ["SÁBADO", "DOMINGO"]],
    [["Seg"], ["Ter", "Qua"]],
    [["Janeiro", "abc"], ["Janeiro", "abc"]],
  ])("%j", (values, expected) => expect(fill(values, 2)).toEqual(expected));
});
