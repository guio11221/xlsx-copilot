import type { Area, Position } from "@xlsx-copilot/core";
import { contains, covers, intersects } from "./areas.ts";
import { EditError } from "./edit-error.ts";

export type Axis = "row" | "col";

export interface Span {
  from: number;
  to: number;
}

const EDGES = { row: ["top", "bottom", "left", "right"], col: ["left", "right", "top", "bottom"] } as const;

/**
 * Acompanha linhas ou colunas inseridas em `at`. Inserir no meio de uma área a
 * faz crescer. Com `across`, só se move o que está naquela faixa.
 */
export function insertIntoMerges(merges: readonly Area[], axis: Axis, at: number, count: number, limit: number, across?: Span): Area[] {
  const [start, end] = EDGES[axis];
  return merges.map((area) => {
    if (area[end] < at || !isWithin(area, axis, across)) return area;
    if (area[end] + count > limit) throw new EditError("Não há espaço: uma área mesclada passaria do fim da planilha.");
    return { ...area, [start]: area[start] < at ? area[start] : area[start] + count, [end]: area[end] + count };
  });
}

/** Acompanha linhas ou colunas excluídas. Uma área que ficar com uma célula só deixa de ser mesclada. */
export function deleteFromMerges(merges: readonly Area[], axis: Axis, at: number, count: number, across?: Span): Area[] {
  const [start, end] = EDGES[axis];
  const last = at + count - 1;
  return merges.flatMap((area) => {
    if (area[end] < at || !isWithin(area, axis, across)) return [area];
    const next = {
      ...area,
      [start]: area[start] > last ? area[start] - count : Math.min(area[start], at),
      [end]: area[end] > last ? area[end] - count : at - 1,
    };
    return next[start] > next[end] || (next.top === next.bottom && next.left === next.right) ? [] : [next];
  });
}

/** Repete as áreas de um trecho copiado até encher um retângulo. As posições partem de zero. */
export function tileMerges(merges: readonly Area[], height: number, width: number, rows: number, cols: number): Area[] {
  const tiled: Area[] = [];
  if (merges.length === 0) return tiled;
  for (let row = 0; row + height <= rows; row += height) for (let col = 0; col + width <= cols; col += width) tiled.push(...merges.map((area) => moveArea(area, row, col)));
  return tiled;
}

export function moveArea({ top, left, bottom, right }: Area, rows: number, cols: number): Area {
  return { top: top + rows, left: left + cols, bottom: bottom + rows, right: right + cols };
}

/** As áreas inteiras dentro de outra, contadas a partir do canto dela. */
export function mergesInside(merges: readonly Area[], area: Area): Area[] {
  return merges.filter((merge) => covers(area, merge)).map((merge) => moveArea(merge, -area.top, -area.left));
}

/** Aumenta uma área até não cortar nenhuma mesclagem ao meio. */
export function expandToMerges(area: Area, merges: readonly Area[]): Area {
  let expanded = area;
  for (let grew = true; grew; ) {
    grew = false;
    for (const merge of merges) {
      if (!intersects(merge, expanded) || covers(expanded, merge)) continue;
      expanded = {
        top: Math.min(expanded.top, merge.top),
        left: Math.min(expanded.left, merge.left),
        bottom: Math.max(expanded.bottom, merge.bottom),
        right: Math.max(expanded.right, merge.right),
      };
      grew = true;
    }
  }
  return expanded;
}

/** Prepara a busca da área mesclada de uma célula, que a tela e as colagens fazem milhares de vezes. */
export function indexMerges(merges: readonly Area[]): (position: Position) => Area | undefined {
  if (merges.length === 0) return () => undefined;
  const byRow = new Map<number, Area[]>();
  for (const area of merges) {
    for (let row = area.top; row <= area.bottom; row++) {
      const line = byRow.get(row);
      if (line) line.push(area);
      else byRow.set(row, [area]);
    }
  }
  return (position) => byRow.get(position.row)?.find((area) => contains(area, position));
}

function isWithin(area: Area, axis: Axis, across: Span | undefined): boolean {
  if (!across) return true;
  const [, , near, far] = EDGES[axis];
  if (area[far] < across.from || area[near] > across.to) return false;
  if (area[near] >= across.from && area[far] <= across.to) return true;
  // Mover só um pedaço da área a deixaria torta.
  throw new EditError("Uma área mesclada fora da tabela está no caminho. Desfaça a mesclagem antes.");
}
