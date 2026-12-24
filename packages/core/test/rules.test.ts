import { describe, expect, it } from "vitest";
import { compileDraft, compileWorkbook, previewWorkbook, type SheetSpec, type WorkbookSpec } from "../src/index.ts";

const book = (sheet: object, ...others: object[]) => ({ version: 1, sheets: [{ name: "A", blocks: [], ...sheet }, ...others] }) as unknown as WorkbookSpec;
const column = (...values: (string | number | boolean | null)[]): SheetSpec["cells"] => Object.fromEntries(values.flatMap((value, index) => (value === null ? [] : [[`A${index + 1}`, { value }]])));
const RED = { fill: "#FF0000" };

/** As linhas da coluna A em que a regra vale. */
const matching = (cells: SheetSpec["cells"], rule: object, range = "A1:A6"): number[] => {
  const preview = previewWorkbook(book({ cells, conditionalFormats: [{ range, style: RED, ...rule }] }));
  expect(preview.problems).toEqual([]);
  return [...preview.sheets[0]!.rules.looks().keys()].map((address) => Number(address.slice(1))).sort((a, b) => a - b);
};

describe("formatação condicional", () => {
  const numbers = column(10, 20, 30, 40, 50, 60);
  it.each<[string, object, number[]]>([
    ["maior", { type: "compare", operator: "greater", value: "40" }, [5, 6]],
    ["entre, com os limites trocados", { type: "compare", operator: "between", value: "40", other: "20" }, [2, 3, 4]],
    ["fora de um intervalo", { type: "compare", operator: "notBetween", value: "20", other: "50" }, [1, 6]],
    ["igual a uma conta com célula fixa", { type: "compare", operator: "equal", value: "$A$1*3" }, [3]],
    ["os 2 maiores", { type: "top", count: 2 }, [5, 6]],
    ["os 50% menores", { type: "top", count: 50, percent: true, bottom: true }, [1, 2, 3]],
    ["acima da média", { type: "average" }, [4, 5, 6]],
    ["abaixo da média", { type: "average", below: true }, [1, 2, 3]],
    ["fórmula relativa", { type: "formula", formula: "MOD(ROW(),2)=0" }, [2, 4, 6]],
    ["fórmula com a célula", { type: "formula", formula: "A1/10>=5" }, [5, 6]],
  ])("%s", (_, rule, expected) => expect(matching(numbers, rule)).toEqual(expected));

  const texts = column("Sul", "norte", "SUL", "", null, "Sudeste");
  it.each<[string, object, number[]]>([
    ["contém", { type: "text", operator: "contains", text: "su" }, [1, 3, 6]],
    ["não contém", { type: "text", operator: "notContains", text: "su" }, [2, 4, 5]],
    ["começa com", { type: "text", operator: "beginsWith", text: "SUL" }, [1, 3]],
    ["termina com", { type: "text", operator: "endsWith", text: "te" }, [2, 6]],
    ["repetidos", { type: "duplicate" }, [1, 3]],
    ["únicos", { type: "duplicate", unique: true }, [2, 6]],
    ["vazias", { type: "blank" }, [4, 5]],
    ["preenchidas", { type: "blank", filled: true }, [1, 2, 3, 6]],
    ["texto igual", { type: "compare", operator: "equal", value: '"sul"' }, [1, 3]],
  ])("%s", (_, rule, expected) => expect(matching(texts, rule)).toEqual(expected));

  it("acha erros e desloca a fórmula nas duas direções", () => {
    expect(matching({ A1: { formula: "1/0" }, A2: { value: 1 } }, { type: "error" })).toEqual([1]);
    const preview = previewWorkbook(book({ cells: { A1: { value: 1 }, B2: { value: 1 } }, conditionalFormats: [{ range: "C1:D2", type: "formula", formula: "A1=1", style: RED }] }));
    expect([...preview.sheets[0]!.rules.looks().keys()]).toEqual(["C1", "D2"]);
  });

  it("soma as regras, com a de cima na frente, e para quando ela manda", () => {
    const looksOf = (stop: boolean) =>
      previewWorkbook(book({
        cells: column(5),
        conditionalFormats: [
          { range: "A1", type: "compare", operator: "greater", value: "1", style: { fill: "#FF0000" }, stop },
          { range: "A1:A2", type: "compare", operator: "greater", value: "2", style: { fill: "#00FF00", bold: true } },
        ],
      })).sheets[0]!.rules.looks().get("A1");
    expect(looksOf(false)).toEqual({ style: { fill: "#FF0000", bold: true } });
    expect(looksOf(true)).toEqual({ style: { fill: "#FF0000" } });
  });

  it("mistura as cores da escala e mede as barras", () => {
    const looks = (rule: object) => previewWorkbook(book({ cells: column(0, 5, 10, "x", -10), conditionalFormats: [rule] })).sheets[0]!.rules.looks();
    const scale = looks({ range: "A1:A4", type: "scale", colors: ["#000000", "#FFFFFF"] });
    expect(Object.fromEntries(scale)).toEqual({ A1: { style: { fill: "#000000" } }, A2: { style: { fill: "#808080" } }, A3: { style: { fill: "#FFFFFF" } } });
    const bars = looks({ range: "A1:A5", type: "bar", color: "#638EC6" });
    expect(Object.fromEntries(bars)).toEqual({ A2: { bar: { color: "#638EC6", size: 0.5 } }, A3: { bar: { color: "#638EC6", size: 1 } } });
  });

  it("percorre só o que tem conteúdo em uma coluna inteira", () => {
    expect(matching(column(1, null, 3), { type: "blank" }, "A1:A1048576")).toEqual([2]);
  });
});

describe("validação de dados", () => {
  const validator = (sheet: object, ...others: object[]) => {
    const preview = previewWorkbook(book(sheet, ...others));
    expect(preview.problems).toEqual([]);
    return preview.sheets[0]!.rules.validator;
  };
  const isValid = (rule: object, value: string | number | boolean, format?: object) => validator({ cells: { A1: { value, ...(format && { format }) } }, validations: [{ range: "A1:A9", ...rule }] }).isValid({ row: 1, col: 1 });

  it.each<[string, object, string | number | boolean, boolean]>([
    ["inteiro", { type: "integer", operator: "between", value: "1", other: "10" }, 5, true],
    ["inteiro quebrado", { type: "integer", operator: "between", value: "1", other: "10" }, 5.5, false],
    ["texto no lugar de número", { type: "number", operator: "greater", value: "0" }, "cinco", false],
    ["tamanho do texto", { type: "length", operator: "lessOrEqual", value: "3" }, "abcd", false],
    ["lista", { type: "list", values: ["Sim", "Não"] }, "Sim", true],
    ["fora da lista", { type: "list", values: ["Sim", "Não"] }, "sim", false],
    ["fórmula", { type: "formula", formula: 'LEFT(A1,2)="BR"' }, "BR-10", true],
    ["fórmula falsa", { type: "formula", formula: 'LEFT(A1,2)="BR"' }, "US-10", false],
  ])("%s", (_, rule, value, expected) => expect(isValid(rule, value)).toBe(expected));

  it("confere datas", () => {
    const rule = { type: "date", operator: "greaterOrEqual", value: "DATE(2026,1,1)" };
    expect(isValid(rule, "2026-06-01", { type: "date" })).toBe(true);
    expect(isValid(rule, "2025-12-31", { type: "date" })).toBe(false);
  });

  it("tira as opções de outra aba, com datas e sem os vazios", () => {
    const other = { name: "Listas", blocks: [], cells: { A1: { value: "Norte" }, A3: { value: "2026-01-02", format: { type: "date" } }, A4: { value: 5, format: { type: "currency", currency: "BRL" } } } };
    const found = validator({ cells: { B1: { value: "NORTE" }, B2: { value: "Leste" }, B3: { value: "2026-01-02", format: { type: "date" } } }, validations: [{ range: "B1:B3", type: "list", source: "Listas!$A$1:$A$9" }] }, other);
    expect(found.optionsAt({ row: 1, col: 2 })).toMatchObject([{ text: "Norte", value: "Norte" }, { text: "02/01/2026", value: "2026-01-02" }, { value: 5 }]);
    expect([1, 2, 3].map((row) => found.isValid({ row, col: 2 }))).toEqual([true, false, true]);
    expect(found.optionsAt({ row: 1, col: 1 })).toBeNull();
  });

  it("só exige conteúdo quando é obrigatório", () => {
    const at = { row: 1, col: 1 };
    expect(validator({ validations: [{ range: "A1", type: "list", values: ["x"] }] }).isValid(at)).toBe(true);
    expect(validator({ validations: [{ range: "A1", type: "list", values: ["x"], required: true }] }).isValid(at)).toBe(false);
  });
});

describe("problemas das regras", () => {
  const style = RED;
  it.each<[string, object, string, string]>([
    ["intervalo", { conditionalFormats: [{ range: "B2:A1", type: "error", style }] }, "RULE_INVALID", "sheets[0].conditionalFormats[0].range"],
    ["segundo limite", { conditionalFormats: [{ range: "A1", type: "compare", operator: "between", value: "1", style }] }, "RULE_INVALID", "sheets[0].conditionalFormats[0].other"],
    ["fórmula", { conditionalFormats: [{ range: "A1", type: "formula", formula: "1+", style }] }, "FORMULA_SYNTAX", "sheets[0].conditionalFormats[0].formula"],
    ["aba", { validations: [{ range: "A1", type: "list", source: "X!A1:A3" }] }, "FORMULA_UNKNOWN_SHEET", "sheets[0].validations[0].source"],
    ["lista de várias colunas", { validations: [{ range: "A1", type: "list", source: "B1:C3" }] }, "RULE_INVALID", "sheets[0].validations[0].source"],
    ["lista sem opções", { validations: [{ range: "A1", type: "list" }] }, "RULE_INVALID", "sheets[0].validations[0]"],
    ["opção com vírgula", { validations: [{ range: "A1", type: "list", values: ["a", "b,c"] }] }, "RULE_INVALID", "sheets[0].validations[0].values[1]"],
    ["sobreposição", { validations: [{ range: "A1:A3", type: "list", values: ["a"] }, { range: "A3:B9", type: "list", values: ["b"] }] }, "RULE_OVERLAP", "sheets[0].validations[1]"],
  ])("%s", (_, sheet, code, path) => {
    const result = compileWorkbook(book(sheet));
    expect(result.ok ? [] : result.problems.map((problem) => [problem.code, problem.path])).toEqual([[code, path]]);
    const { workbook } = compileDraft(book(sheet));
    expect(workbook.sheets[0]!.conditionalFormats.length + workbook.sheets[0]!.validations.length).toBe(code === "RULE_OVERLAP" ? 1 : 0);
  });
});
