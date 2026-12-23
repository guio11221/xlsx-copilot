import { parseAddress, parseRange, previewWorkbook, type Chart, type ChartType, type CompiledChart, type SheetSpec, type WorkbookSpec } from "@xlsx-copilot/core";
import { describe, expect, it } from "vitest";
import { moveBox, placeOfBox, resizeBox } from "../src/chart/place.ts";
import { createPlot } from "../src/chart/plot.ts";
import { createScale } from "../src/chart/scale.ts";
import { checkChartRange, normalizeChartRange, suggestChartSource } from "../src/document/charts.ts";
import { applyCommand, type Command } from "../src/document/commands.ts";
import { indexCells } from "../src/grid/cells.ts";
import { createMetrics } from "../src/grid/metrics.ts";

const CHART: Chart = { id: "chart1", type: "column", at: "E2", width: 480, height: 288, categories: "A2:A4", series: [{ nameFrom: "B1", values: "B2:B4" }, { nameFrom: "C1", values: "C2:C4" }] };
const make = (rows: (string | number | null)[][], sheet: Partial<SheetSpec> = {}): WorkbookSpec => ({
  version: 1,
  sheets: [
    { name: "Dados", blocks: [], cells: Object.fromEntries(rows.flatMap((row, r) => row.flatMap((value, c) => (value === null ? [] : [[`${"ABCDEFG"[c]}${r + 1}`, { value }]])))), ...sheet },
    { name: "Painel", blocks: [], charts: [{ ...CHART, categories: "Dados!A2:A4", series: [{ values: "Dados!B2:B4" }] }] },
  ],
});
const ROWS = [["Mês", "Receita", "Despesa"], ["Jan", 10, 4], ["Fev", 12, 5], ["Mar", 9, 7]];
const BOOK = make(ROWS, { charts: [CHART] });
const run = (command: Command, spec = BOOK) => {
  const next = applyCommand(spec, command);
  return { spec: next, own: next.sheets[0]?.charts?.[0], other: next.sheets.at(-1)?.charts?.[0] };
};

describe("gráficos no documento", () => {
  it("cria, muda e exclui, sem deixar uma lista vazia", () => {
    const changed = run({ type: "setChart", sheet: 0, id: "chart1", change: { title: "Vendas", categories: null } });
    expect(changed.own).toEqual({ ...CHART, title: "Vendas", categories: undefined });
    expect(Object.keys(changed.own!)).not.toContain("categories");
    expect(run({ type: "removeChart", sheet: 0, id: "chart1" }).spec.sheets[0]).not.toHaveProperty("charts");
    expect(run({ type: "removeChart", sheet: 0, id: "nada" }).spec).toBe(BOOK);
  });

  it("acompanha linhas inseridas, na própria aba e nas outras", () => {
    const { own, other } = run({ type: "insertLines", sheet: 0, axis: "row", at: 3, count: 2 });
    expect(own).toMatchObject({ at: "E2", categories: "A2:A6", series: [{ nameFrom: "B1", values: "B2:B6" }, {}] });
    expect(other).toMatchObject({ at: "E2", categories: "Dados!A2:A6", series: [{ values: "Dados!B2:B6" }] });
    expect(run({ type: "insertLines", sheet: 0, axis: "row", at: 1, count: 1 }).own).toMatchObject({ at: "E3", categories: "A3:A5" });
  });

  it("perde a série cuja coluna foi excluída, e anda com a célula dele", () => {
    const { own, other } = run({ type: "deleteLines", sheet: 0, axis: "col", at: 2, count: 1 });
    expect(own).toMatchObject({ at: "D2", categories: "A2:A4", series: [{ nameFrom: "B1", values: "B2:B4" }] });
    expect(own!.series).toHaveLength(1);
    expect(other!.series).toEqual([]);
  });

  it("acompanha os dados recortados e a troca do nome da aba", () => {
    const cells = [["Receita"], [10], [12], [9]].map((row) => row.map((value) => ({ cell: { value: value! }, text: String(value) })));
    const moved = run({ type: "writeClip", sheet: 0, at: parseAddress("G1")!, cells, movedFrom: { sheet: 0, area: parseRange("B1:B4")! } });
    expect(moved.own!.series[0]).toEqual({ nameFrom: "G1", values: "G2:G4" });
    expect(moved.other!.series[0]).toEqual({ values: "Dados!G2:G4" });
    expect(run({ type: "renameSheet", sheet: 0, name: "Ano 1" }).other).toMatchObject({ categories: "'Ano 1'!A2:A4" });
    expect(run({ type: "removeSheet", sheet: 0 }).other).not.toHaveProperty("categories");
  });

  it("cresce com a tabela que ganha linhas", () => {
    const table = { id: "t", type: "table" as const, at: "A1", columns: [{ key: "a", header: "A", type: "text" as const }, { key: "b", header: "B", type: "number" as const }], rows: [{ a: "x", b: 1 }, { a: "y", b: 2 }] };
    const spec = make([], { cells: {}, blocks: [table], charts: [{ ...CHART, categories: "A2:A3", series: [{ values: "B2:B3" }] }] });
    expect(run({ type: "insertTableRows", sheet: 0, block: 0, row: 2, count: 1 }, spec).own).toMatchObject({ categories: "A2:A4", series: [{ values: "B2:B4" }] });
  });

  it("outras edições não mexem na lista", () => {
    const { spec } = run({ type: "writeTexts", sheet: 0, at: { row: 9, col: 1 }, texts: [["x"]] });
    expect(spec.sheets[0]!.charts).toBe(BOOK.sheets[0]!.charts);
    expect(previewWorkbook(spec).problems).toEqual([]);
  });

  it("aceita intervalos copiados de fórmulas e explica os errados", () => {
    expect(normalizeChartRange("=$b$2:$b$9")).toBe("B2:B9");
    expect(normalizeChartRange("'Ano 1'!$B$9:$B$2")).toBe("'Ano 1'!B2:B9");
    expect(checkChartRange("Dados!B2:B9", ["Dados"])).toBeUndefined();
    expect(checkChartRange("B2:C9", ["Dados"])).toMatch("coluna só");
    expect(checkChartRange("Nada!B2", ["Dados"])).toMatch("Nada");
    expect(checkChartRange("B2:B3", ["Dados"], true)).toMatch("célula só");
  });
});

describe("dados sugeridos", () => {
  const suggest = (rows: (string | number | null)[][], range: string, type: ChartType = "column", isExact = false) => {
    const cells = indexCells(previewWorkbook(make(rows)).sheets[0]!);
    return suggestChartSource(parseRange(range)!, (position) => ({ value: cells.at(position)?.value ?? null, isDate: false }), type, { isExact });
  };

  it("separa títulos, categorias e séries", () => {
    expect(suggest(ROWS, "A1:C4")).toEqual({ categories: "A2:A4", series: [{ nameFrom: "B1", values: "B2:B4" }, { nameFrom: "C1", values: "C2:C4" }] });
  });
  it("deixa de fora o título da planilha e o total, a não ser que tenham sido selecionados", () => {
    const rows = [["Resumo", null], ["Mês", "Valor"], ["Jan", 1], ["Fev", 2], ["Total", 3]];
    expect(suggest(rows, "A1:B5")).toEqual({ categories: "A3:A4", series: [{ nameFrom: "B2", values: "B3:B4" }] });
    expect(suggest(rows, "A2:B5", "column", true)!.categories).toBe("A3:A5");
  });
  it("usa as linhas como séries quando há mais colunas", () => {
    expect(suggest([["", "Jan", "Fev", "Mar", "Abr"], ["Norte", 1, 2, 3, 4], ["Sul", 5, 6, 7, 8]], "A1:E3")).toEqual({ categories: "B1:E1", series: [{ nameFrom: "A2", values: "B2:E2" }, { nameFrom: "A3", values: "B3:E3" }] });
  });
  it("aceita só números, e recusa quando não há nenhum", () => {
    expect(suggest([[1], [2], [3]], "A1:A3")).toEqual({ series: [{ values: "A1:A3" }] });
    expect(suggest([["a"], ["b"]], "A1:A2")).toBeNull();
  });
  it("entende anos como títulos quando o canto está vazio", () => {
    expect(suggest([[null, 2023, 2024], ["Norte", 1, 2], ["Sul", 3, 4], ["Leste", 3, 4]], "A1:C4")).toEqual({ categories: "A2:A4", series: [{ nameFrom: "B1", values: "B2:B4" }, { nameFrom: "C1", values: "C2:C4" }] });
  });
  it("na dispersão, a primeira coluna de números é o eixo X", () => {
    expect(suggest([["Peso", "Altura"], [60, 1.7], [80, 1.8], [70, 1.6]], "A1:B4", "scatter")).toEqual({ categories: "A2:A4", series: [{ nameFrom: "B1", values: "B2:B4" }] });
  });
});

describe("desenho do gráfico", () => {
  const compiled = (change: Partial<Chart>, rows = ROWS): CompiledChart => previewWorkbook(make(rows, { charts: [{ ...CHART, ...change }] })).sheets[0]!.charts[0]!;
  const measure = (text: string, size: number) => text.length * size * 0.5;

  it("escolhe números redondos que cobrem os valores", () => {
    expect(createScale([3, 47], true, 5).ticks).toEqual([0, 10, 20, 30, 40, 50]);
    expect(createScale([-0.12, 0.31], true, 5).ticks).toEqual([-0.2, -0.1, 0, 0.1, 0.2, 0.3, 0.4]);
    expect(createScale([1000, 1010], false, 5).min).toBeGreaterThan(900);
    expect(createScale([1000, 1010], true, 5).min).toBe(0);
    for (const values of [[], [0], [5], [-5], [1e-9], [1e15, 2e15]]) {
      const { min, max, ticks } = createScale(values, true, 5);
      expect(max).toBeGreaterThan(min);
      expect(ticks.length).toBeLessThan(12);
    }
  });

  it.each(["column", "bar", "line", "area", "pie", "doughnut", "scatter"] as const)("%s nunca gera medidas inválidas, nem com dados estranhos", (type) => {
    for (const rows of [ROWS, [["x", "a"], ["", -5], ["b", 0], ["c", 3]], [["x", "a", "b"], ["b", 0, 0]], [["x"]]]) {
      for (const stack of [undefined, "normal", "percent"] as const) {
        for (const size of [{ width: 120, height: 90 }, { width: 900, height: 500 }]) {
          const chart = compiled({ type, ...size, labels: true, title: "Um título bem comprido para caber", legend: "right", ...(stack && { stack }) }, rows);
          const plot = createPlot(chart, measure);
          const text = JSON.stringify([plot.shapes, plot.texts]);
          expect(text).not.toMatch(/NaN|Infinity|undefined|null/);
          for (let x = 0; x < size.width; x += 20) plot.tipAt(x, size.height / 2);
        }
      }
    }
  });

  it("mostra na dica todas as séries da categoria sob o mouse", () => {
    const tip = createPlot(compiled({}), measure).tipAt(240, 120)!;
    expect(tip.title).toBe("Fev");
    expect(tip.rows.map(({ name, value }) => [name, value])).toEqual([["Receita", "12"], ["Despesa", "5"]]);
  });

  it("nas barras, a primeira categoria fica em cima, a não ser que se peça o contrário", () => {
    const heightOf = (change: Partial<Chart>, name: string) => createPlot(compiled({ type: "bar", ...change }), measure).texts.find(({ text }) => text === name)!.y;
    expect(heightOf({}, "Jan")).toBeLessThan(heightOf({}, "Mar"));
    expect(heightOf({ firstAtBottom: true }, "Jan")).toBeGreaterThan(heightOf({ firstAtBottom: true }, "Mar"));
  });

  it("avisa quando não há o que desenhar", () => {
    expect(createPlot(compiled({ series: [] }), measure).texts.at(-1)!.text).toBe("Escolha os dados do gráfico");
  });
});

describe("mover e redimensionar", () => {
  const metrics = createMetrics(previewWorkbook(make(ROWS)).sheets[0]!, 1);
  const box = { left: 200, top: 100, width: 300, height: 200 };

  it("volta para a célula do canto, com a distância até ela", () => {
    const { at, offset } = placeOfBox(moveBox(box, 10, 5), metrics);
    const cell = parseAddress(at)!;
    expect(metrics.cols.startOf(cell.col) + offset.x).toBe(210);
    expect(metrics.rows.startOf(cell.row) + offset.y).toBe(105);
    expect(placeOfBox(moveBox(box, -900, -900), metrics)).toMatchObject({ at: "A1", offset: { x: 0, y: 0 } });
  });

  it("mantém parado o lado oposto ao que se puxa, até no tamanho mínimo", () => {
    expect(resizeBox(box, "nw", 20, 10, 1, false)).toEqual({ left: 220, top: 110, width: 280, height: 190 });
    expect(resizeBox(box, "w", 900, 0, 1, false)).toEqual({ left: 380, top: 100, width: 120, height: 200 });
    expect(resizeBox(box, "se", 150, 0, 1, true)).toMatchObject({ width: 450, height: 300 });
  });
});
