import { describe, expect, it } from "vitest";
import { compileWorkbook, formatLines, groupLines, parseLines, previewWorkbook, type WorkbookSpec } from "../src/index.ts";

const book = (extra: object): WorkbookSpec => ({ version: 1, sheets: [{ name: "A", blocks: [], ...extra }] }) as WorkbookSpec;
const problems = (extra: object) => {
  const result = compileWorkbook(book(extra));
  return result.ok ? [] : result.problems.map(({ code, path }) => `${code} ${path}`);
};
const preview = (extra: object) => previewWorkbook(book(extra)).sheets[0]!;

it("lê, escreve e junta faixas de linhas e colunas", () => {
  expect(parseLines("8:12", "row")).toEqual({ from: 8, to: 12 });
  expect(parseLines("AA", "col")).toEqual({ from: 27, to: 27 });
  expect(["", "0", "5:3", "1:2:3", "A", "1048577"].map((text) => parseLines(text, "row"))).toEqual([null, null, null, null, null, null]);
  expect(formatLines({ from: 2, to: 4 }, "col")).toBe("B:D");
  expect(groupLines([5, 3, 4, 9, 9])).toEqual([{ from: 3, to: 5 }, { from: 9, to: 9 }]);
});

describe("o que fica escondido", () => {
  it.each<[string, object, string[]]>([
    ["aceita faixas", { hidden: { rows: ["3", "5:9"], columns: ["B:D"] } }, []],
    ["recusa faixas malformadas", { hidden: { rows: ["3:3", "B"], columns: ["2"] } }, ["HIDDEN_INVALID sheets[0].hidden.rows[0]", "HIDDEN_INVALID sheets[0].hidden.rows[1]", "HIDDEN_INVALID sheets[0].hidden.columns[0]"]],
    ["recusa linhas demais", { hidden: { rows: ["1:1048576"], columns: [] } }, ["HIDDEN_INVALID sheets[0].hidden.rows[0]"]],
    ["recusa um filtro sem intervalo", { filter: { range: "A1", columns: {} } }, ["FILTER_INVALID sheets[0].filter.range"]],
    ["recusa uma coluna fora do filtro", { filter: { range: "A1:B9", columns: { C: ["x"], b: ["x"] } } }, ["FILTER_INVALID sheets[0].filter.columns.C", "FILTER_INVALID sheets[0].filter.columns.b"]],
  ])("%s", (_name, extra, expected) => expect(problems(extra)).toEqual(expected));

  it("o filtro compara o texto que aparece, já calculado, em todas as colunas", () => {
    const cells = {
      A1: { value: "Nome" }, B1: { value: "Valor" },
      A2: { value: "Ana" }, B2: { value: 1000, format: { type: "currency", currency: "BRL", decimals: 2 } },
      A3: { value: "ANA " }, B3: { formula: "B2*2", format: { type: "currency", currency: "BRL", decimals: 2 } },
      B4: { value: 5 },
      A9: { value: "fora do filtro" },
    };
    const hidden = (columns: object) => [...preview({ cells, filter: { range: "A1:B6", columns } }).hiddenRows];
    expect(hidden({})).toEqual([]);
    expect(hidden({ A: ["ana"] })).toEqual([4]);
    expect(hidden({ A: ["ana", ""], B: ["R$ 2.000,00"] }).sort()).toEqual([2, 4]);
    expect(hidden({ A: [] })).toEqual([2, 3, 4]);
  });

  it("soma as linhas escondidas à mão às do filtro", () => {
    const sheet = preview({ cells: { A1: { value: "x" }, A2: { value: 1 }, A3: { value: 2 } }, hidden: { rows: ["8"], columns: ["C"] }, filter: { range: "A1:A3", columns: { A: ["1"] } } });
    expect([...sheet.hiddenRows]).toEqual([8, 3]);
    expect([...sheet.filter!.hiddenRows]).toEqual([3]);
    expect([...sheet.hiddenColumns]).toEqual([3]);
  });

  it("um gráfico deixa de fora o que não aparece", () => {
    const sheet = preview({
      cells: { A1: { value: "x" }, A2: { value: 1 }, A3: { value: 2 }, A4: { value: 3 } },
      hidden: { rows: ["1", "3"], columns: [] },
      charts: [{ id: "g", type: "line", at: "C1", series: [{ name: "=A1", values: "A2:A4" }].map(({ values }) => ({ name: "A1", values })) }],
    });
    expect(sheet.charts[0]!.series[0]).toMatchObject({ values: [1, 3] });
  });
});

it("a cor da borda de uma coluna não passa para a que a célula escolheu", () => {
  const table = { id: "t", type: "table", at: "A1", columns: [{ key: "a", header: "A", type: "text", style: { borders: ["left"], borderLines: { left: { style: "thick" } } } }], rows: [{ a: "x" }, { a: "y" }] };
  const { cells } = preview({ blocks: [table], cells: { A3: { style: { borders: ["left"] } } } });
  expect(cells.find(({ row }) => row === 2)!.style!.borderLines).toEqual({ left: { style: "thick" } });
  expect(cells.find(({ row }) => row === 3)!.style!.borderLines).toBeUndefined();
});
