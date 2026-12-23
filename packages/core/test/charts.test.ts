import { describe, expect, it } from "vitest";
import { compileWorkbook, parseChartRange, previewWorkbook, type CompiledChart, type WorkbookInput, type WorkbookSpec } from "../src/index.ts";

type ChartInput = NonNullable<WorkbookInput["sheets"][number]["charts"]>[number];

const cells = {
  A1: { value: "Mês" }, B1: { value: "Vendas" }, C1: { value: 2024 },
  A2: { value: "Jan" }, B2: { value: 10.5, format: { type: "currency", currency: "BRL" } }, C2: { value: 1 },
  A3: { value: "Fev" }, B3: { formula: "B2*2" }, C3: { value: "texto" },
  A4: { value: "Mar" }, B4: { formula: "1/0" },
} as const;
const book = (chart: Partial<ChartInput>, name = "Vendas de maio"): WorkbookInput => ({
  version: 1,
  sheets: [{ name, cells, charts: [{ id: "g", type: "column", at: "E2", categories: "A2:A4", series: [{ nameFrom: "B1", values: "B2:B4" }], ...chart }] }, { name: "Outra", cells: { B2: { value: 7 } } }],
});
const compile = (input: WorkbookInput): CompiledChart => {
  const result = compileWorkbook(input);
  if (!result.ok) throw new Error(JSON.stringify(result.problems));
  return result.workbook.sheets[0]!.charts[0]!;
};
const problemsOf = (chart: Partial<ChartInput>) => {
  const result = compileWorkbook(book(chart));
  return result.ok ? [] : result.problems.map(({ code, path }) => `${code} ${path}`);
};

describe("gráficos", () => {
  it("lê os valores já calculados, com endereços na escrita do Excel", () => {
    const chart = compile(book({}));
    expect(chart.origin).toEqual({ row: 2, col: 5 });
    expect(chart.categories).toMatchObject({ ref: "'Vendas de maio'!$A$2:$A$4", values: ["Jan", "Fev", "Mar"] });
    // Um erro interrompe a linha em vez de valer zero.
    expect(chart.series[0]).toMatchObject({ name: "Vendas", nameRef: "'Vendas de maio'!$B$1", values: [10.5, 21, null], format: { type: "currency" } });
    expect(chart).toMatchObject({ width: 480, height: 288, legend: "none", labels: false, markers: true });
  });

  it("trata texto como zero e célula vazia como falta, como o Excel", () => {
    expect(compile(book({ series: [{ nameFrom: "C1", values: "C2:C4" }] })).series[0]).toMatchObject({ name: "2024", values: [1, 0, null] });
  });

  it("dá nome e cor às séries que não têm, e legenda quando há várias", () => {
    const chart = compile(book({ series: [{ values: "B2:B3" }, { name: "Meta", values: "Outra!B2:B2", color: "#112233" }] }));
    expect(chart.series.map(({ name, color }) => [name, color])).toEqual([["Série 1", "#257DE0"], ["Meta", "#112233"]]);
    expect(chart.series[1]).toMatchObject({ ref: "Outra!$B$2", values: [7] });
    expect(chart.legend).toBe("bottom");
  });

  it("em pizza, usa só a primeira série e uma cor por fatia", () => {
    const chart = compile(book({ type: "pie", stack: "normal", series: [{ values: "B2:B4", pointColors: ["#000000"] }, { values: "C2:C4" }] }));
    expect(chart.series).toHaveLength(1);
    expect(chart.series[0]!.pointColors).toEqual(["#000000", "#F47230", "#00B894"]);
    expect(chart).not.toHaveProperty("stack");
  });

  it("aponta cada campo com problema", () => {
    expect(problemsOf({ at: "1A" })).toEqual(["CHART_POSITION_INVALID sheets[0].charts[0].at"]);
    expect(problemsOf({ categories: "A2:B4" })).toEqual(["CHART_RANGE_INVALID sheets[0].charts[0].categories"]);
    expect(problemsOf({ series: [{ values: "Nada!A1:A2" }] })).toEqual(["CHART_UNKNOWN_SHEET sheets[0].charts[0].series[0].values"]);
    expect(problemsOf({ series: [{ nameFrom: "A1:A2", values: "B2" }] })).toEqual(["CHART_RANGE_INVALID sheets[0].charts[0].series[0].nameFrom"]);
    expect(problemsOf({ series: [{ values: "A1:A32001" }] })).toEqual(["CHART_TOO_LARGE sheets[0].charts[0].series[0].values"]);
    expect(problemsOf({ title: "a\u0001" })).toEqual(["TEXT_INVALID sheets[0].charts[0].title"]);
  });

  it("limita os pontos do documento inteiro", () => {
    expect(problemsOf({ series: Array.from({ length: 7 }, () => ({ values: "B1:B32000" })) })).toEqual(["CHART_TOO_LARGE sheets[0].charts[0].series[6].values"]);
  });

  it("recusa dois gráficos com o mesmo id", () => {
    const input = book({});
    input.sheets[0]!.charts!.push(input.sheets[0]!.charts![0]!);
    expect(compileWorkbook(input)).toMatchObject({ ok: false, problems: [{ code: "CHART_ID_DUPLICATED" }] });
  });

  it("na prévia, mostra o que dá", () => {
    const input = book({ width: 480, height: 288, series: [{ values: "???" }, { values: "B2:B3" }] });
    const { sheets, problems } = previewWorkbook({ ...input, sheets: input.sheets.map((sheet) => ({ blocks: [], ...sheet })) } as WorkbookSpec);
    expect(problems).toHaveLength(1);
    expect(sheets[0]!.charts[0]!.series.map(({ name }) => name)).toEqual(["Série 2"]);
  });

  it("lê intervalos com e sem aba", () => {
    expect(parseChartRange("'Vendas d''Ávila'!B2")).toEqual({ sheet: "Vendas d'Ávila", area: { top: 2, left: 2, bottom: 2, right: 2 } });
    expect(parseChartRange("B2:B9")).toMatchObject({ sheet: null });
    for (const text of ["", "B", "B2:", "$B$2", "a!b!B2", "SUM(B2)"]) expect(parseChartRange(text), text).toBeNull();
  });
});
