import { FormulaSyntaxError, fromFileFormula, isSameSheet, parseFormula, referencedRanges } from "@xlsx-copilot/core";
import type { LossCode } from "./losses.ts";
import { expandNames } from "./names.ts";
import { expandWholeLines, outsideQuotes } from "./whole-lines.ts";

export type TranslatedFormula = { formula: string } | { loss: LossCode; detail?: string };

/**
 * Confere se o motor calcula a fórmula. Se não, diz por quê.
 *
 * @param sheetNames abas trazidas do arquivo, que as fórmulas podem citar.
 * @param names nomes definidos, que o nosso documento não tem e são trocados pelo conteúdo.
 */
export function translateFormula(source: string, sheetName: string, sheetNames: readonly string[], names: ReadonlyMap<string, string>): TranslatedFormula {
  const formula = expandWholeLines(removeOwnName(expandNames(fromFileFormula(source), names), sheetName));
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

const withoutQuotes = (formula: string): string => formula.replace(/"(?:[^"]|"")*"/g, '""');
