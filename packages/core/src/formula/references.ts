import { walk, type CellReference, type Expression } from "./ast.ts";

export interface ReferencedRange {
  from: CellReference;
  to: CellReference;
  /** Ausente quando é a mesma aba da fórmula. */
  sheet?: string;
}

/** Todas as células que a fórmula lê, na ordem em que aparecem. */
export function referencedRanges(expression: Expression): ReferencedRange[] {
  const ranges: ReferencedRange[] = [];
  walk(expression, (node) => {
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
