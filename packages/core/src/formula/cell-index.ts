import type { Position } from "../excel/address.ts";

/** Células de uma aba, organizadas por coluna para achar rápido as de um intervalo. */
export class CellIndex<T> {
  readonly #columns = new Map<number, Map<number, T>>();
  lastRow = 0;

  set({ row, col }: Position, value: T): void {
    let column = this.#columns.get(col);
    if (!column) this.#columns.set(col, (column = new Map()));
    column.set(row, value);
    this.lastRow = Math.max(this.lastRow, row);
  }

  get(row: number, col: number): T | undefined {
    return this.#columns.get(col)?.get(row);
  }

  /** Só percorre o que existe: A1:A1048576 custa o mesmo que o conteúdo da coluna. */
  *within(from: Position, to: Position): Generator<{ row: number; col: number; value: T }> {
    const columns =
      to.col - from.col < this.#columns.size
        ? Array.from({ length: to.col - from.col + 1 }, (_, index) => from.col + index)
        : [...this.#columns.keys()].filter((col) => col >= from.col && col <= to.col).sort((a, b) => a - b);
    for (const col of columns) {
      const column = this.#columns.get(col);
      if (!column) continue;
      if (to.row - from.row < column.size) {
        for (let row = from.row; row <= to.row; row++) {
          const value = column.get(row);
          if (value !== undefined) yield { row, col, value };
        }
      } else {
        for (const [row, value] of column) if (row >= from.row && row <= to.row) yield { row, col, value };
      }
    }
  }
}
