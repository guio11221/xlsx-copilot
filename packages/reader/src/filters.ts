import { columnLetter, displayValue, formatLines, groupLines, parseLines, parseRange, previewWorkbook, type CompiledCell, type WorkbookSpec } from "@xlsx-copilot/core";
import type { LossList } from "./losses.ts";
import type { RawFilter } from "./worksheet.ts";

/**
 * Refaz os filtros de um arquivo.
 *
 * O arquivo diz o que foi escolhido em textos que dependem do idioma e do
 * formato, e há filtros por cor, por média e por comparação. Em vez de entender
 * cada um, olhamos o resultado: as linhas à vista mostram o que foi aceito em
 * cada coluna. Se essa escolha esconder exatamente as mesmas linhas, o filtro é
 * o mesmo. Se não, as linhas continuam escondidas, sem o filtro.
 *
 * Muda o documento recebido.
 */
export function restoreFilters(spec: WorkbookSpec, filters: readonly (RawFilter | null)[], losses: LossList): void {
  if (!filters.some((filter) => filter && filter.columns.size > 0)) return;
  const { sheets } = previewWorkbook(spec);
  filters.forEach((raw, index) => {
    const sheet = spec.sheets[index]!;
    const area = sheet.filter && parseRange(sheet.filter.range);
    if (!raw || raw.columns.size === 0 || !area) return;

    const texts = new Map<string, string>();
    let lastRow = area.top;
    const textKey = (row: number, col: number) => `${row},${col}`;
    for (const cell of sheets[index]!.cells as readonly CompiledCell[]) {
      if (cell.row <= area.top || cell.row > area.bottom || cell.col < area.left || cell.col > area.right || cell.value === null) continue;
      texts.set(textKey(cell.row, cell.col), displayValue(cell.value, cell.format));
      lastRow = Math.max(lastRow, cell.row);
    }
    const textAt = (row: number, col: number) => texts.get(textKey(row, col)) ?? "";
    const hidden = new Set(sheet.hidden?.rows.flatMap((lines) => numbers(parseLines(lines, "row"))));
    const rows = numbers({ from: area.top + 1, to: lastRow });
    const accepted = [...raw.columns]
      .filter((column) => column >= 0 && column <= area.right - area.left)
      .map((column) => {
        const col = area.left + column;
        return { col, texts: new Set(rows.filter((row) => !hidden.has(row)).map((row) => textAt(row, col))) };
      });
    const isSame = rows.every((row) => accepted.every(({ col, texts: allowed }) => allowed.has(textAt(row, col))) !== hidden.has(row));
    if (!isSame) return losses.add("autoFilter");

    const { hidden: _hidden, ...rest } = sheet;
    const others = groupLines([...hidden].filter((row) => row <= area.top || row > lastRow)).map((lines) => formatLines(lines, "row"));
    const columns = sheet.hidden?.columns ?? [];
    spec.sheets[index] = {
      ...rest,
      ...((others.length > 0 || columns.length > 0) && { hidden: { rows: others, columns } }),
      filter: { ...sheet.filter!, columns: Object.fromEntries(accepted.map(({ col, texts: allowed }) => [columnLetter(col), [...allowed]])) },
    };
  });
}

const numbers = (lines: { from: number; to: number } | null): number[] => (lines ? Array.from({ length: Math.max(lines.to - lines.from + 1, 0) }, (_, index) => lines.from + index) : []);
