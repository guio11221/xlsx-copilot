import type { Block, PathSegment, SheetSpec } from "@xlsx-copilot/spec";
import { formatAddress, formatRange, parseAddress, parseRange, type Area } from "../excel/address.ts";
import type { ProblemList } from "../problem-list.ts";
import { isStyleOnly } from "./cells.ts";
import { overlaps, type Placement } from "./layout.ts";

/**
 * Teto de células dentro das áreas mescladas de uma aba. O arquivo grava cada
 * uma delas, e um `A1:XFD1048576` de poucas letras esgotaria a memória.
 */
export const MAX_MERGED_CELLS = 200_000;

/** Confere as áreas mescladas de uma aba. As que tiverem problema ficam de fora do resultado. */
export function analyzeMerges(
  sheet: SheetSpec,
  placements: ReadonlyMap<Block, Placement>,
  sheetPath: readonly PathSegment[],
  problems: ProblemList,
): Area[] {
  const { merges = [], cells = {} } = sheet;
  if (merges.length === 0) return [];

  const found: { area: Area; path: PathSegment[] }[] = [];
  let total = 0;
  merges.forEach((range, index) => {
    const path = [...sheetPath, "merges", index];
    const area = parseRange(range);
    // Só a forma "A1:C1", para a mesma área nunca ter duas escritas.
    if (!area || formatRange(area) !== range || (area.top === area.bottom && area.left === area.right)) {
      problems.add("MERGE_INVALID", path, `"${range}" não é uma área com mais de uma célula, como A1:C1.`);
      return;
    }
    const size = (area.bottom - area.top + 1) * (area.right - area.left + 1);
    if (total + size > MAX_MERGED_CELLS) {
      problems.add("MERGE_INVALID", path, `As áreas mescladas de uma aba não podem somar mais de ${MAX_MERGED_CELLS} células.`);
      return;
    }
    total += size;
    found.push({ area, path });
  });

  const occupied = [...placements].flatMap(([block, { areas }]) => areas.map((area) => ({ block, area })));
  const accepted: Area[] = [];
  // De cima para baixo, basta comparar com as que ainda não terminaram.
  let open: Area[] = [];
  for (const { area, path } of found.toSorted((a, b) => a.area.top - b.area.top || a.area.left - b.area.left)) {
    open = open.filter(({ bottom }) => bottom >= area.top);
    const other = open.find((candidate) => overlaps(candidate, area));
    if (other) {
      problems.add("MERGE_OVERLAP", path, `As áreas mescladas ${formatRange(area)} e ${formatRange(other)} se sobrepõem.`);
      continue;
    }
    // Um título ou um resumo pode ocupar a primeira célula. Uma tabela precisa de todas as dela.
    const hidden = occupied.find(({ block, area: part }) => overlaps(part, area) && (block.type === "table" || part.top !== area.top || part.left !== area.left));
    if (hidden) {
      const address = formatAddress({ row: Math.max(hidden.area.top, area.top), col: Math.max(hidden.area.left, area.left) });
      problems.add("MERGE_OVERLAP", path, `A área mesclada ${formatRange(area)} cobre um bloco na célula ${address}.`);
      continue;
    }
    open.push(area);
    accepted.push(area);
  }

  const byRow = Map.groupBy(accepted.flatMap((area) => Array.from({ length: area.bottom - area.top + 1 }, (_, index) => ({ row: area.top + index, area }))), ({ row }) => row);
  for (const [address, cell] of Object.entries(cells)) {
    if (isStyleOnly(cell)) continue;
    const position = parseAddress(address);
    const over = position && byRow.get(position.row)?.find(({ area }) => position.col >= area.left && position.col <= area.right)?.area;
    if (!over || (position.row === over.top && position.col === over.left)) continue;
    problems.add("MERGE_HIDES_CONTENT", [...sheetPath, "cells", address], `O conteúdo de ${address} fica escondido pela área mesclada ${formatRange(over)}.`);
  }
  return accepted;
}
