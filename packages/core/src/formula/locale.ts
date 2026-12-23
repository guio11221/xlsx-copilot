import { infoOf, isFunctionName, PORTUGUESE_NAMES, portugueseName } from "./functions.ts";

/**
 * Tradução entre a fórmula do arquivo, sempre em inglês, e a que o usuário do
 * Excel em português escreve: `SUM(A1,1.5)` e `SOMA(A1;1,5)`.
 *
 * Trabalha sobre o texto, e não sobre a fórmula interpretada, para funcionar
 * também enquanto ela está incompleta. Textos entre aspas, nomes de abas e nomes
 * de colunas entre chaves nunca são alterados.
 */
const PARTS = /"(?:[^"]|"")*"?|'(?:[^']|'')*'?|[\p{L}\d_.]+!|\{[^{}]*\}?|\p{L}[\p{L}\d_.]*|\d+(?:[.,]\d+)?|[;,]/gu;

/** @example fromPortuguese("SOMA(A1;1,5)") // "SUM(A1,1.5)" */
export function fromPortuguese(formula: string): string {
  return formula.replace(PARTS, (part, offset: number) => {
    if (part.endsWith("!")) return part;
    if (part === ";") return ",";
    if (/^\d/.test(part)) return part.replace(",", ".");
    if (!/^\p{L}/u.test(part)) return part;
    const upper = part.toUpperCase();
    if (/^\s*\(/.test(formula.slice(offset + part.length))) return PORTUGUESE_NAMES.get(upper) ?? upper;
    return upper === "VERDADEIRO" ? "TRUE" : upper === "FALSO" ? "FALSE" : part;
  });
}

/** @example toPortuguese("SUM(A1,1.5)") // "SOMA(A1;1,5)" */
export function toPortuguese(formula: string): string {
  return formula.replace(PARTS, (part, offset: number) => {
    if (part.endsWith("!")) return part;
    if (part === ",") return ";";
    if (/^\d/.test(part)) return part.replace(".", ",");
    if (!/^\p{L}/u.test(part)) return part;
    const upper = part.toUpperCase();
    if (/^\s*\(/.test(formula.slice(offset + part.length))) return isFunctionName(upper) ? portugueseName(upper) : part;
    return upper === "TRUE" ? "VERDADEIRO" : upper === "FALSE" ? "FALSO" : part;
  });
}

/**
 * O arquivo xlsx marca com `_xlfn.` as funções criadas depois do formato. Sem a
 * marca, o Excel mostra `#NAME?` até alguém editar a célula.
 *
 * @example toFileFormula("XLOOKUP(A1,B:B,C:C)") // "_xlfn.XLOOKUP(A1,B:B,C:C)"
 */
export function toFileFormula(formula: string): string {
  return formula.replace(PARTS, (part, offset: number) => {
    const isCall = formula[offset + part.length] === "(";
    return isCall && isFunctionName(part) && infoOf(part).isNew ? `_xlfn.${part}` : part;
  });
}

/** O inverso de `toFileFormula`, para ler um arquivo. O LibreOffice grava `TRUE` como uma função, `TRUE()`. */
export function fromFileFormula(formula: string): string {
  return formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\p{L}\d_.])(?:_xlfn\.|_xlws\.)+|(?<![\p{L}\d_.])(?:TRUE|FALSE)\(\)/giu, (part) =>
    part.startsWith("_") ? "" : /^[TF]/i.test(part) ? part.slice(0, -2) : part,
  );
}
