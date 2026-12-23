import type { PathSegment, SheetSpec } from "@xlsx-copilot/spec";
import { columnLetter, formatLines, formatRange, parseAddress, parseLines, parseRange, type Area } from "../excel/address.ts";
import type { ProblemList } from "../problem-list.ts";

/** Teto de linhas escondidas à mão em uma aba. Cada uma é gravada no arquivo. */
export const MAX_HIDDEN_ROWS = 200_000;

export interface AnalyzedFilter {
  area: Area;
  /** Os textos aceitos em cada coluna, em minúsculas, pelo número dela na aba. */
  columns: Map<number, ReadonlySet<string>>;
}

/** Lê as linhas ou as colunas escondidas de uma aba. */
export function analyzeHidden(sheet: SheetSpec, axis: "row" | "col", sheetPath: readonly PathSegment[], problems: ProblemList): Set<number> {
  const field = axis === "row" ? "rows" : "columns";
  const hidden = new Set<number>();
  sheet.hidden?.[field].forEach((text, index) => {
    const lines = parseLines(text, axis);
    const path = [...sheetPath, "hidden", field, index];
    if (!lines || formatLines(lines, axis) !== text) {
      problems.add("HIDDEN_INVALID", path, `"${text}" não é uma faixa de ${axis === "row" ? "linhas, como 5 ou 8:12" : "colunas, como C ou B:D"}.`);
      return;
    }
    if (hidden.size + lines.to - lines.from + 1 > MAX_HIDDEN_ROWS) {
      problems.add("HIDDEN_INVALID", path, `Uma aba pode ter até ${MAX_HIDDEN_ROWS} linhas escondidas.`);
      return;
    }
    for (let line = lines.from; line <= lines.to; line++) hidden.add(line);
  });
  return hidden;
}

export function analyzeFilter({ filter }: SheetSpec, sheetPath: readonly PathSegment[], problems: ProblemList): AnalyzedFilter | null {
  if (!filter) return null;
  const path = [...sheetPath, "filter"];
  const area = parseRange(filter.range);
  if (!area || formatRange(area) !== filter.range) {
    problems.add("FILTER_INVALID", [...path, "range"], `"${filter.range}" não é um intervalo, como A1:D20.`);
    return null;
  }
  const columns = new Map<number, ReadonlySet<string>>();
  for (const [letter, texts] of Object.entries(filter.columns)) {
    const col = parseAddress(`${letter}1`)?.col ?? 0;
    if (letter !== columnLetter(col) || col < area.left || col > area.right) {
      problems.add("FILTER_INVALID", [...path, "columns", letter], `"${letter}" não é uma coluna do filtro, que vai de ${columnLetter(area.left)} a ${columnLetter(area.right)}.`);
      continue;
    }
    columns.set(col, new Set(texts.map(filterKey)));
  }
  return { area, columns };
}

/** Como no Excel, um filtro não diferencia maiúsculas. */
export const filterKey = (text: string): string => text.trim().toLowerCase();
