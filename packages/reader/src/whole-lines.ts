import { EXCEL } from "@xlsx-copilot/core";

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

/** Aplica uma troca só fora dos textos entre aspas. */
export function outsideQuotes(formula: string, replace: (part: string) => string): string {
  return formula
    .split(/("(?:[^"]|"")*")/)
    .map((part, index) => (index % 2 === 0 ? replace(part) : part))
    .join("");
}
