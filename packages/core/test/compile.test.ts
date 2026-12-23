import { describe, expect, it } from "vitest";
import { compileWorkbook, MAX_PROBLEMS, previewWorkbook, renameInFormula, type CompiledSheet, type WorkbookSpec } from "../src/index.ts";

const column = (key: string, type = "number", extra = {}) => ({ key, header: key.toUpperCase(), type, ...extra });
const formula = (key: string, source: string) => column(key, "formula", { formula: source });
const table = (columns: object[], rows: object[] = [], extra = {}) => ({ id: "t", type: "table", at: "A1", columns, rows, ...extra });
const text = (id: string, extra: object) => ({ id, type: "text", text: id, ...extra });
const workbook = (...blocks: object[]) => ({ version: 1, sheets: [{ name: "Aba", blocks }] });

function compile(...blocks: object[]): CompiledSheet {
  const result = compileWorkbook(workbook(...blocks));
  if (!result.ok) throw new Error(JSON.stringify(result.problems));
  return result.workbook.sheets[0]!;
}
const cellAt = (sheet: CompiledSheet, row: number, col: number) => sheet.cells.find((c) => c.row === row && c.col === col);

function problemsOf(input: unknown): string[] {
  const result = compileWorkbook(input);
  return result.ok ? [] : result.problems.map((p) => `${p.code} ${p.path}`);
}

describe("compilação", () => {
  it("calcula fórmulas que dependem de outras, em qualquer ordem", () => {
    const sheet = compile(table([formula("c", "{b} + 1"), formula("b", "{a} * 2"), column("a")], [{ a: 5 }]));
    expect(cellAt(sheet, 2, 1)).toMatchObject({ formula: "B2+1", value: 11 });
  });

  it("move o que está abaixo quando a tabela cresce", () => {
    const blocks = (rows: object[]) => [
      table([column("a"), column("b")], rows),
      { id: "s", type: "summary", below: "t", column: "b", fn: "sum", label: "Total" },
      text("obs", { below: "s", gap: 1 }),
    ];
    const small = compile(...blocks([{ b: 1 }]));
    expect(cellAt(small, 3, 2)).toMatchObject({ formula: "SUM(B2:B2)", value: 1 });
    const large = compile(...blocks([{ b: 1 }, { b: 2 }, { b: 3 }]));
    expect(cellAt(large, 5, 1)).toMatchObject({ value: "Total" });
    expect(cellAt(large, 5, 2)).toMatchObject({ formula: "SUM(B2:B4)", value: 6 });
    expect(cellAt(large, 7, 1)).toMatchObject({ value: "obs" });
  });

  it("alinha o resumo à tabela mesmo quando ele está abaixo de outro bloco", () => {
    const sheet = compile(
      { id: "s", type: "summary", table: "t", below: "nota", column: "b", fn: "max" },
      text("nota", { at: "A9" }),
      table([column("a"), column("b")], [{ b: 7 }], { at: "C1" }),
    );
    expect(cellAt(sheet, 10, 4)).toMatchObject({ formula: "MAX(D2:D2)", value: 7 });
  });

  it("reserva uma linha para a tabela vazia", () => {
    const sheet = compile(table([column("a")]), { id: "s", type: "summary", below: "t", column: "a", fn: "sum" });
    expect(cellAt(sheet, 3, 1)).toMatchObject({ formula: "SUM(A2:A2)", value: 0 });
  });

  it("conta textos preenchidos", () => {
    const rows = [{ a: "x" }, { a: null }, { a: "y" }];
    const sheet = compile(table([column("a", "text")], rows), { id: "s", type: "summary", below: "t", column: "a", fn: "count" });
    expect(cellAt(sheet, 5, 1)).toMatchObject({ formula: "COUNTA(A2:A4)", value: 2 });
  });

  it("mantém zeros à esquerda e trata = como texto", () => {
    const sheet = compile(table([column("a", "text")], [{ a: "00123" }, { a: "=1+1" }]));
    expect(cellAt(sheet, 2, 1)).toMatchObject({ value: "00123", numberFormat: "@" });
    expect(cellAt(sheet, 3, 1)).toMatchObject({ value: "=1+1" });
    expect(cellAt(sheet, 3, 1)?.formula).toBeUndefined();
  });

  it("não confunde uma coluna com propriedades do JavaScript", () => {
    const sheet = compile(table([column("constructor"), column("a")], [{ a: 1 }]));
    expect(cellAt(sheet, 2, 1)?.value).toBeNull();
  });
});

describe("problemas", () => {
  const T = "sheets[0].blocks[0]";
  it.each<[string, unknown, string[]]>([
    ["chave repetida", workbook(table([column("a"), column("a")])), [`COLUMN_KEY_DUPLICATED ${T}.columns[1].key`]],
    ["coluna inexistente", workbook(table([formula("a", "{x}")])), [`FORMULA_UNKNOWN_COLUMN ${T}.columns[0].formula`]],
    ["fórmula mal escrita", workbook(table([formula("a", "1+")])), [`FORMULA_SYNTAX ${T}.columns[0].formula`]],
    ["fórmula que cita a si mesma", workbook(table([formula("a", "{a}")])), [`FORMULA_CIRCULAR_REFERENCE ${T}.columns[0].formula`]],
    ["ciclo, sem culpar quem só depende dele", workbook(table([formula("a", "{b}"), formula("b", "{c}"), formula("c", "{b}")])), [`FORMULA_CIRCULAR_REFERENCE ${T}.columns[1].formula`]],
    ["tipo errado", workbook(table([column("a")], [{ a: "5" }])), [`VALUE_TYPE_MISMATCH ${T}.rows[0].a`]],
    ["data impossível", workbook(table([column("a", "date")], [{ a: "2025-02-30" }])), [`VALUE_DATE_INVALID ${T}.rows[0].a`]],
    ["dígitos demais", workbook(table([column("a")], [{ a: 1234567890123456 }])), [`VALUE_PRECISION_LOSS ${T}.rows[0].a`]],
    ["caractere de controle", workbook(table([column("a", "text")], [{ a: "x\u0000" }])), [`TEXT_INVALID ${T}.rows[0].a`]],
    ["texto longo", workbook(text("a", { at: "A1", text: "x".repeat(32_768) })), [`TEXT_INVALID ${T}.text`]],
    ["valor em coluna de fórmula", workbook(table([formula("a", "1")], [{ a: 1 }])), [`ROW_FORMULA_COLUMN ${T}.rows[0].a`]],
    ["linha com coluna inexistente", workbook(table([column("a")], [{ b: 1 }])), [`ROW_UNKNOWN_COLUMN ${T}.rows[0].b`]],
    ["sem posição", workbook(text("a", {})), [`BLOCK_POSITION_INVALID ${T}`]],
    ["endereço inválido", workbook(text("a", { at: "1A" })), [`BLOCK_POSITION_INVALID ${T}.at`]],
    ["bloco acima inexistente", workbook(text("a", { below: "x" })), [`BLOCK_UNKNOWN_REFERENCE ${T}.below`]],
    ["blocos em círculo", workbook(text("a", { below: "b" }), text("b", { below: "a" })), [`BLOCK_CIRCULAR_REFERENCE ${T}.below`]],
    ["fora da planilha", workbook(table([column("a")], [], { at: "A1048576" })), [`BLOCK_OUT_OF_SHEET ${T}`]],
    ["sobreposição", workbook(table([column("a")], [{}, {}]), text("b", { at: "A3" })), ["BLOCK_OVERLAP sheets[0].blocks[1]"]],
    ["soma de texto", workbook(table([column("a", "text")]), { id: "s", type: "summary", below: "t", column: "a", fn: "sum" }), ["SUMMARY_TYPE_MISMATCH sheets[0].blocks[1].fn"]],
    ["rótulo sem espaço", workbook(table([column("a")]), { id: "s", type: "summary", below: "t", column: "a", fn: "sum", label: "T" }), ["SUMMARY_LABEL_NO_SPACE sheets[0].blocks[1].label"]],
    ["resumo sem tabela", workbook({ id: "s", type: "summary", at: "A1", column: "a", fn: "sum" }), [`SUMMARY_TABLE_INVALID ${T}`]],
    ["abas repetidas", { version: 1, sheets: [{ name: "Aba" }, { name: "ABA" }] }, ["SHEET_NAME_DUPLICATED sheets[1].name"]],
    ["nome de aba inválido", { version: 1, sheets: [{ name: "a/b" }, { name: "x".repeat(32) }] }, ["SHEET_NAME_INVALID sheets[0].name", "SHEET_NAME_INVALID sheets[1].name"]],
  ])("%s", (_name, input, expected) => {
    expect(problemsOf(input)).toEqual(expected);
  });

  it("mede a fórmula já com os endereços finais", () => {
    const source = Array(2000).fill("{a}").join("+");
    expect(problemsOf(workbook(table([column("a"), formula("b", source)], [], { at: "XFA1000000" })))).toEqual([
      `FORMULA_TOO_LONG ${T}.columns[1].formula`,
    ]);
  });

  it("limita a quantidade e avisa que há mais", () => {
    const rows = Array.from({ length: 1000 }, () => ({ a: "x" }));
    const result = compileWorkbook(workbook(table([column("a")], rows)));
    expect(result).toMatchObject({ ok: false, truncated: true });
    if (!result.ok) expect(result.problems).toHaveLength(MAX_PROBLEMS);
  });

  it("respeita o limite de células, contando as vazias", () => {
    const input = workbook(table([column("a"), column("b")], Array.from({ length: 10 }, () => ({}))));
    expect(compileWorkbook(input, { maxCells: 22 }).ok).toBe(true);
    expect(compileWorkbook(input, { maxCells: 21 })).toMatchObject({ ok: false, problems: [{ code: "DOCUMENT_TOO_LARGE" }] });
  });

  it("aguenta uma corrente longa de blocos e de fórmulas", () => {
    const blocks = Array.from({ length: 1000 }, (_, i) => text(`b${i}`, i === 999 ? { at: "A1" } : { below: `b${i + 1}` }));
    const columns = Array.from({ length: 5000 }, (_, i) => formula(`c${i}`, i === 4999 ? "1" : `{c${i + 1}}`));
    expect(problemsOf(workbook(...blocks))).toEqual([]);
    expect(problemsOf(workbook(table(columns)))).toEqual([]);
  });
});

describe("prévia", () => {
  const preview = (...blocks: object[]) => previewWorkbook(workbook(...blocks) as WorkbookSpec);

  it("mostra a planilha mesmo com fórmulas erradas", () => {
    const columns = [column("a"), formula("ruim", "{x}"), formula("depende", "{ruim} + 1"), formula("ciclo", "{ciclo}"), formula("boa", "{a} * 2")];
    const { sheets, problems } = preview(table(columns, [{ a: 5 }]));
    const NAME = { error: "#NAME?" };
    expect([1, 2, 3, 4, 5].map((col) => cellAt(sheets[0]!, 2, col)?.value)).toEqual([5, NAME, NAME, NAME, 10]);
    expect(problems.map((p) => p.code)).toEqual(["FORMULA_UNKNOWN_COLUMN", "FORMULA_CIRCULAR_REFERENCE"]);
  });

  it("mostra o valor inválido como foi digitado", () => {
    const { sheets } = preview(table([column("a"), column("d", "date")], [{ a: "abc", d: "2026-02-31" }]));
    expect(cellAt(sheets[0]!, 2, 1)?.value).toBe("abc");
    expect(cellAt(sheets[0]!, 2, 2)?.value).toBe("2026-02-31");
  });

  it("não falha com um resumo de tabela que não coube", () => {
    const summary = { id: "s", type: "summary", at: "D1", table: "t", column: "a", fn: "sum" };
    const { sheets, problems } = preview(table([column("a")], [], { at: "A1048576" }), summary);
    expect(problems).toHaveLength(1);
    expect(sheets[0]).toMatchObject({ cells: [], blocks: [{ index: 1 }] });
  });
});

it("renomeia colunas na fórmula sem mexer nos textos", () => {
  expect(renameInFormula('{ a } + {ab} & "{a}" + {a', "a", "n")).toBe('{n} + {ab} & "{a}" + {a');
});
