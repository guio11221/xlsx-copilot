import { walk, type CellReference, type Expression } from "./ast.ts";
import type { FunctionName } from "./functions.ts";

export interface ReferencedRange {
  from: CellReference;
  to: CellReference;
  /** Ausente quando é a mesma aba da fórmula. */
  sheet?: string;
}

/** Funções que só olham onde o intervalo está, e não o que há nele. */
const POSITION_FUNCTIONS: ReadonlySet<FunctionName> = new Set(["ROW", "COLUMN", "ROWS", "COLUMNS"]);

/**
 * Todas as células que a fórmula cita, na ordem em que aparecem. Com `onlyRead`, só
 * as que mudam o resultado: `ROWS(A$1:A1)` escrita em A1 não é uma referência circular.
 */
export function referencedRanges(expression: Expression, { onlyRead = false } = {}): ReferencedRange[] {
  const ranges: ReferencedRange[] = [];
  const skipped = new Set<Expression>();
  walk(expression, (node) => {
    if (skipped.has(node)) return;
    if (onlyRead && node.kind === "call" && POSITION_FUNCTIONS.has(node.name)) node.args.forEach((arg) => skipped.add(arg));
    if (node.kind === "cell") ranges.push(rangeIn(node.sheet, node.ref, node.ref));
    if (node.kind === "range") ranges.push(rangeIn(node.sheet, node.from, node.to));
    // SUMIF e AVERAGEIF leem a partir do canto do terceiro argumento uma área do tamanho do
    // primeiro, que pode ser maior do que a escrita na fórmula.
    if (node.kind === "call" && (node.name === "SUMIF" || node.name === "AVERAGEIF") && node.args[2]) {
      const [tested, , summed] = node.args.map(asRange);
      if (!tested || !summed) return;
      const to = { ...summed.from, row: summed.from.row + tested.to.row - tested.from.row, col: summed.from.col + tested.to.col - tested.from.col };
      ranges.push(rangeIn(summed.sheet, summed.from, to));
    }
  });
  return ranges;
}

function asRange(node: Expression): ReferencedRange | null {
  if (node.kind === "range") return rangeIn(node.sheet, node.from, node.to);
  return node.kind === "cell" ? rangeIn(node.sheet, node.ref, node.ref) : null;
}

function rangeIn(sheet: string | undefined, from: CellReference, to: CellReference): ReferencedRange {
  return { from, to, ...(sheet !== undefined && { sheet }) };
}
