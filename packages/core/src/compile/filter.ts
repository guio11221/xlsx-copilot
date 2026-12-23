import { filterKey, type AnalyzedFilter } from "../analysis/visibility.ts";
import { serialToDate } from "../excel/dates.ts";
import { displayValue } from "../excel/display.ts";
import { momentParts } from "../excel/format-code.ts";
import { CellIndex } from "../formula/cell-index.ts";
import type { CompiledCell, CompiledFilter } from "./compiled.ts";

/** Descobre quais linhas o filtro esconde: as que têm, em alguma coluna, um texto que não foi aceito. */
export function compileFilter({ area, columns }: AnalyzedFilter, cells: readonly CompiledCell[]): CompiledFilter {
  const hiddenRows = new Set<number>();
  if (columns.size === 0) return { area, columns: [], hiddenRows };

  const filtered = new CellIndex<CompiledCell>();
  let lastRow = area.top;
  for (const cell of cells) {
    if (cell.row <= area.top || cell.row > area.bottom || cell.col < area.left || cell.col > area.right) continue;
    // Além do último conteúdo não há o que esconder, mesmo que o filtro vá até o fim da planilha.
    if (cell.value !== null) lastRow = Math.max(lastRow, cell.row);
    if (columns.has(cell.col)) filtered.set(cell, cell);
  }

  const found = [...columns].map(([col, accepted]) => {
    const texts = new Map<string, string>();
    const dates = new Set<string>();
    for (let row = area.top + 1; row <= lastRow; row++) {
      const cell = filtered.get(row, col);
      const text = cell ? displayValue(cell.value, cell.format) : "";
      if (!accepted.has(filterKey(text))) {
        hiddenRows.add(row);
        continue;
      }
      // O arquivo guarda as datas de um filtro como datas, e não como texto.
      const date = typeof cell?.value === "number" && Number.isInteger(cell.value) && momentParts(cell.format)?.date ? serialToDate(cell.value) : null;
      if (date !== null) dates.add(date);
      else if (text !== "") texts.set(filterKey(text), text);
    }
    return { index: col - area.left, texts: [...texts.values()], dates: [...dates], acceptsBlank: accepted.has("") };
  });
  return { area, columns: found.sort((a, b) => a.index - b.index), hiddenRows };
}
