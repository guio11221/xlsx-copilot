import type { Block, Position, PreviewBlock } from "@xlsx-copilot/core";

/** O que existe em uma célula da grade, em termos do documento. */
export type Target =
  | { kind: "text"; block: number }
  | { kind: "summary"; block: number; part: "label" | "value" }
  | { kind: "header"; block: number; column: number }
  | { kind: "data"; block: number; column: number; row: number };

/** Descobre a que bloco uma célula pertence. `null` se for uma célula livre. */
export function findTarget(blocks: readonly Block[], placed: readonly PreviewBlock[], { row, col }: Position): Target | null {
  for (const { index, areas } of placed) {
    const part = areas.findIndex((area) => row >= area.top && row <= area.bottom && col >= area.left && col <= area.right);
    const area = areas[part];
    const block = blocks[index];
    if (!area || !block) continue;
    if (block.type === "text") return { kind: "text", block: index };
    // Com rótulo são duas áreas, e o rótulo é a primeira.
    if (block.type === "summary") return { kind: "summary", block: index, part: part === areas.length - 1 ? "value" : "label" };
    const column = col - area.left;
    return row === area.top ? { kind: "header", block: index, column } : { kind: "data", block: index, column, row: row - area.top - 1 };
  }
  return null;
}
