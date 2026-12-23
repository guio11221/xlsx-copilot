import { parseRange, previewWorkbook, type SheetSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { indexCells } from "../src/grid/cells.ts";
import { createMetrics, pixelsToPoints } from "../src/grid/metrics.ts";
import { fitSelection, isOneCell, selectCell, selectLines, selectRange, step, stepInsideVisible } from "../src/grid/selection.ts";
import { wrapLines } from "../src/grid/wrap.ts";

describe("quebra de texto", () => {
  // Cada letra vale 1, então a largura é a quantidade de letras.
  const wrap = (text: string, width: number) => wrapLines(text, width, (part) => part.length);
  it.each<[string, number, string[]]>([
    ["um dois três", 7, ["um dois", "três"]],
    ["um dois", 100, ["um dois"]],
    ["linha 1\nlinha 2\r\n\nfim", 100, ["linha 1", "linha 2", "", "fim"]],
    ["abcdefgh", 3, ["abc", "def", "gh"]],
    ["um abcdefgh ij", 4, ["um", "abcd", "efgh", "ij"]],
    ["  recuo grande", 7, ["  recuo", "grande"]],
    ["", 5, [""]],
    ["abc", 0, ["a", "b", "c"]],
  ])("%j em %i", (text, width, lines) => expect(wrap(text, width)).toEqual(lines));
});

const preview = (sheet: Partial<SheetSpec>) => previewWorkbook({ version: 1, sheets: [{ name: "A", blocks: [], ...sheet }] }).sheets[0]!;

describe("altura das linhas", () => {
  it("a altura escolhida vale mais que a do conteúdo", () => {
    const { rows } = createMetrics(preview({ cells: { A1: { value: "a", style: { fontSize: 30 } }, A2: { value: "a", style: { fontSize: 30 } } }, rowHeights: { 1: 15 } }), 1);
    expect([rows.sizeOf(1), rows.sizeOf(2), rows.sizeOf(3)]).toEqual([20, 54, 20]);
    expect(pixelsToPoints(20)).toBe(15);
  });
});

describe("seleção com áreas mescladas", () => {
  const cells = indexCells(preview({ merges: ["B2:D3", "B5:B6"], cells: { B2: { value: 1 } } }));
  const at = (range: string) => {
    const { top, left, bottom, right } = parseRange(range)!;
    return fitSelection(selectRange({ row: top, col: left }, { row: bottom, col: right }), cells);
  };

  it("nunca corta uma área e digita na primeira célula", () => {
    expect(at("C3:C3")).toMatchObject({ active: { row: 2, col: 2 }, area: parseRange("B2:D3") });
    expect(at("A3:B5").area).toEqual(parseRange("A2:D6"));
    expect(isOneCell(at("C3:C3"), cells)).toBe(true);
    expect(isOneCell(at("A1:B1"), cells)).toBe(false);
    expect(fitSelection(selectLines("col", 3, 3), cells).area).toMatchObject({ left: 3, right: 3 });
  });

  it("as setas saem pela borda", () => {
    const from = { row: 2, col: 2 };
    expect([step(from, 1, 0, cells), step(from, -1, 0, cells), step(from, 0, 1, cells), step(from, 0, -1, cells)]).toEqual([
      { row: 4, col: 2 }, { row: 1, col: 2 }, { row: 2, col: 5 }, { row: 2, col: 1 },
    ]);
    expect(step({ row: 9, col: 9 }, 0, 1, cells)).toEqual({ row: 9, col: 10 });
  });

  it("Tab dentro da seleção pula as células escondidas", () => {
    const area = parseRange("A2:E3")!;
    expect(stepInsideVisible(area, { row: 2, col: 2 }, 0, 1, cells)).toEqual({ row: 2, col: 5 });
    expect(stepInsideVisible(area, { row: 3, col: 1 }, 0, 1, cells)).toEqual({ row: 3, col: 5 });
    expect(stepInsideVisible(area, { row: 2, col: 5 }, 1, 0, cells)).toEqual({ row: 3, col: 5 });
    expect(selectCell({ row: 1, col: 1 }).area).toEqual(parseRange("A1:A1"));
  });
});
