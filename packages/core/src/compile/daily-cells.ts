import type { AnalyzedCell, SheetFinder } from "../analysis/cells.ts";
import { walk, type Expression } from "../formula/ast.ts";
import type { FunctionName } from "../formula/functions.ts";
import { CellIndex } from "../formula/cell-index.ts";
import { referencedRanges } from "../formula/references.ts";

const VOLATILE: ReadonlySet<FunctionName> = new Set(["TODAY", "NOW", "RAND", "RANDBETWEEN"]);

/**
 * Descobre as fórmulas cujo resultado muda com o tempo: as que usam TODAY, NOW
 * ou um número aleatório, e as que leem alguma delas. Precisa receber as fórmulas na ordem de cálculo.
 */
export class DailyCells {
  readonly #isNeeded: boolean;
  /** As encontradas, por aba. */
  readonly #found = new Map<number, CellIndex<true>>();

  constructor(formulas: readonly AnalyzedCell[]) {
    // Quase nenhum documento usa essas funções, e nesses não há o que procurar.
    this.#isNeeded = formulas.some(({ expression }) => expression && isVolatile(expression));
  }

  check({ expression, sheet, row, col }: AnalyzedCell, findSheet: SheetFinder): boolean {
    if (!this.#isNeeded || !expression) return false;
    const isDaily =
      isVolatile(expression) ||
      referencedRanges(expression, { onlyRead: true }).some(({ from, to, sheet: name }) => {
        const found = this.#found.get(name === undefined ? sheet : (findSheet(name) ?? -1));
        return found?.within(from, to).next().done === false;
      });
    if (!isDaily) return false;
    let cells = this.#found.get(sheet);
    if (!cells) this.#found.set(sheet, (cells = new CellIndex()));
    cells.set({ row, col }, true);
    return true;
  }
}

function isVolatile(expression: Expression): boolean {
  let found = false;
  walk(expression, (node) => {
    if (node.kind === "call" && VOLATILE.has(node.name)) found = true;
  });
  return found;
}
