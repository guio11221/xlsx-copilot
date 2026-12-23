import { EXCEL, FormulaSyntaxError, fromFileFormula, isSameSheet, parseFormula, referencedRanges } from "@xlsx-copilot/core";
import type { LossCode } from "./losses.ts";

/**
 * Escreve colunas e linhas inteiras como intervalos comuns, que o motor entende.
 *
 * @example expandWholeLines("SUM(B:B)") // "SUM(B$1:B$1048576)"
 */
export function expandWholeLines(formula: string): string {
  if (!formula.includes(":")) return formula;
  return outsideQuotes(formula, (part) =>
    part
      .replace(/(?<![\w.$:\p{L}])(\$?[A-Z]{1,3}):(\$?[A-Z]{1,3})(?![\w.(!\p{L}])/gu, `$1$$1:$2$$${EXCEL.maxRows}`)
      .replace(/(?<![\w.$:\p{L}])(\$?\d+):(\$?\d+)(?![\w.(!\p{L}])/gu, "$$A$1:$$XFD$2"),
  );
}

export type TranslatedFormula = { formula: string } | { loss: LossCode; detail?: string };

/**
 * Confere se o motor calcula a fórmula. Se não, diz por quê.
 *
 * @param sheetNames abas trazidas do arquivo, que as fórmulas podem citar.
 */
export function translateFormula(source: string, sheetName: string, sheetNames: readonly string[]): TranslatedFormula {
  const formula = expandWholeLines(removeOwnName(fromFileFormula(source), sheetName));
  try {
    const ranges = referencedRanges(parseFormula(formula, { references: "cell" }));
    const isKnownSheet = ({ sheet }: { sheet?: string }) => sheet === undefined || sheetNames.some((name) => isSameSheet(name, sheet));
    return ranges.every(isKnownSheet) ? { formula } : { loss: "formulaExternal" };
  } catch (error) {
    if (!(error instanceof FormulaSyntaxError)) throw error;
    const outside = withoutQuotes(formula);
    const unknown = [...outside.matchAll(/([A-Za-z_][\w.]*)\(/g)].map(([, name]) => name!.toUpperCase());
    const missing = unknown.find((name) => !isKnown(name));
    if (missing) return { loss: "formulaFunction", detail: missing };
    // "[1]Plan1!A1" é outro arquivo, e "Jan:Mar!A1" soma a mesma célula de várias abas.
    if (/\[|[^\s(,]+:[^\s(,:]+!/.test(outside)) return { loss: "formulaExternal" };
    return { loss: "formulaOther" };
  }
}

/** Dentro da própria aba, `Vendas!A1` é só `A1`. */
function removeOwnName(formula: string, sheetName: string): string {
  if (!formula.includes("!")) return formula;
  const plain = sheetName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const quoted = plain.replaceAll("'", "''");
  // Depois de "]" o nome é de uma aba de outro arquivo.
  return outsideQuotes(formula, (part) => part.replace(new RegExp(`(?<![\\]\\w.'\\p{L}])(?:'${quoted}'|${plain})!`, "giu"), ""));
}

function isKnown(name: string): boolean {
  try {
    parseFormula(`${name}()`, { references: "cell" });
    return true;
  } catch (error) {
    // Uma função conhecida reclama da falta de argumentos, e não do nome.
    return /argumento/.test((error as Error).message);
  }
}

/** Aplica uma troca só fora dos textos entre aspas. */
function outsideQuotes(formula: string, replace: (part: string) => string): string {
  return formula
    .split(/("(?:[^"]|"")*")/)
    .map((part, index) => (index % 2 === 0 ? replace(part) : part))
    .join("");
}

const withoutQuotes = (formula: string): string => formula.replace(/"(?:[^"]|"")*"/g, '""');
