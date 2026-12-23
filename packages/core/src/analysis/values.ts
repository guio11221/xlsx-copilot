import type { Column, RowValue } from "@xlsx-copilot/spec";
import { dateToSerial, momentToSerial } from "../excel/dates.ts";
import { checkFormatCode, momentParts } from "../excel/format-code.ts";
import { checkCellText } from "../excel/text.ts";
import type { ProblemCode } from "../problem-list.ts";

const EXPECTED: Record<Exclude<Column["type"], "formula">, { type: string; name: string }> = {
  text: { type: "string", name: "um texto entre aspas" },
  boolean: { type: "boolean", name: "true ou false" },
  number: { type: "number", name: "um número" },
  currency: { type: "number", name: "um número" },
  percent: { type: "number", name: "um número (0.1 para 10%)" },
  date: { type: "string", name: "uma data no formato AAAA-MM-DD" },
  custom: { type: "number", name: "um número" },
};

/** Confere se um valor serve para a coluna. Devolve `null` quando está tudo certo. */
export function checkValue(column: Column, value: RowValue): { code: ProblemCode; message: string } | null {
  // O título é o que o usuário vê; a chave já está no caminho do problema.
  const name = column.header.trim() || column.key;
  if (column.type === "formula") {
    return { code: "ROW_FORMULA_COLUMN", message: `"${name}" é calculada por fórmula e não recebe valor.` };
  }
  if (value === null) return null;

  // Com o código errado, não dá para saber o que a coluna espera, e o erro do código já basta.
  if (column.type === "custom" && checkFormatCode(column.code) !== null) return null;
  if (column.type === "custom" && typeof value === "string" && momentParts(column)) {
    if (momentToSerial(value) !== null) return null;
    return { code: "VALUE_DATE_INVALID", message: `"${value}" não é uma hora nem uma data. Use 14:30, 2026-12-23 ou 2026-12-23T14:30.` };
  }
  const expected = EXPECTED[column.type];
  if (typeof value !== expected.type) {
    return { code: "VALUE_TYPE_MISMATCH", message: `A coluna "${name}" espera ${expected.name}.` };
  }
  if (column.type === "date" && dateToSerial(value as string) === null) {
    return { code: "VALUE_DATE_INVALID", message: `"${value}" não é uma data válida. Use AAAA-MM-DD, a partir de 1900.` };
  }
  if (typeof value === "string") {
    const message = checkCellText(value);
    return message ? { code: "TEXT_INVALID", message } : null;
  }
  if (typeof value === "number" && losesPrecision(value)) return { code: "VALUE_PRECISION_LOSS", message: PRECISION_MESSAGE };
  return null;
}

export const PRECISION_MESSAGE = "O número tem mais de 15 dígitos e perderia o final no Excel. Se for um código, use texto.";

/**
 * O Excel guarda só 15 dígitos significativos: acima disso ele troca o final
 * por zeros sem avisar. Por isso recusamos em vez de gravar. Decimais ficam de
 * fora: 0.1+0.2 tem 17 dígitos e é um valor legítimo.
 */
export function losesPrecision(value: number): boolean {
  return Number.isInteger(value) && Number(value.toPrecision(15)) !== value;
}
