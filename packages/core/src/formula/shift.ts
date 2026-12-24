import { EXCEL } from "../excel/limits.ts";
import type { CellReference, Expression } from "./ast.ts";
import { walk } from "./ast.ts";

/** A mesma fórmula, como ficaria copiada para outra célula: só as partes sem `$` se deslocam. */
export function shiftExpression(expression: Expression, rows: number, cols: number): Expression {
  if (rows === 0 && cols === 0) return expression;
  const move = (ref: CellReference): CellReference | null => {
    const row = ref.fixedRow ? ref.row : ref.row + rows;
    const col = ref.fixedCol ? ref.col : ref.col + cols;
    return row < 1 || col < 1 || row > EXCEL.maxRows || col > EXCEL.maxColumns ? null : { ...ref, row, col };
  };
  const shift = (node: Expression): Expression => {
    switch (node.kind) {
      case "cell": {
        const ref = move(node.ref);
        return ref ? { ...node, ref } : { kind: "error", error: "#REF!" };
      }
      case "range": {
        const [from, to] = [move(node.from), move(node.to)];
        return from && to ? { ...node, from, to } : { kind: "error", error: "#REF!" };
      }
      case "unary":
        return { ...node, operand: shift(node.operand) };
      case "binary":
        return { ...node, left: shift(node.left), right: shift(node.right) };
      case "group":
        return { ...node, inner: shift(node.inner) };
      case "call":
        return { ...node, args: node.args.map(shift) };
      default:
        return node;
    }
  };
  return shift(expression);
}

/** Diz se a fórmula dá o mesmo resultado em qualquer célula. */
export function isSameEverywhere(expression: Expression): boolean {
  let same = true;
  const isFixed = (ref: CellReference) => ref.fixedCol && ref.fixedRow;
  walk(expression, (node) => {
    if (node.kind === "cell" && !isFixed(node.ref)) same = false;
    if (node.kind === "range" && !(isFixed(node.from) && isFixed(node.to))) same = false;
    // Sem argumento, são a linha e a coluna da própria célula.
    if (node.kind === "call" && (((node.name === "ROW" || node.name === "COLUMN") && node.args.length === 0) || node.name === "RAND" || node.name === "RANDBETWEEN")) same = false;
  });
  return same;
}
