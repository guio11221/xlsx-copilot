import { columnLetter } from "../excel/address.ts";
import type { CellReference, Expression } from "./ast.ts";
import { printSheetPrefix } from "./sheet-ref.ts";

/**
 * Escreve a fórmula na sintaxe do arquivo xlsx: nomes em inglês, vírgula entre
 * argumentos e sem o `=` inicial.
 *
 * @param addressOf converte a chave de uma coluna no endereço da célula, como `B2`.
 */
export function printFormula(expression: Expression, addressOf: (key: string) => string): string {
  const prefix = (sheet: string | undefined) => (sheet === undefined ? "" : printSheetPrefix(sheet));
  const print = (node: Expression): string => {
    switch (node.kind) {
      case "number":
        return String(node.value).toUpperCase();
      case "string":
        return `"${node.value.replaceAll('"', '""')}"`;
      case "boolean":
        return node.value ? "TRUE" : "FALSE";
      case "column":
        return addressOf(node.key);
      case "cell":
        return prefix(node.sheet) + printReference(node.ref);
      case "range":
        return `${prefix(node.sheet)}${printReference(node.from)}:${printReference(node.to)}`;
      case "error":
        return node.error;
      case "empty":
        return "";
      case "unary":
        return node.operator + print(node.operand);
      case "binary":
        return print(node.left) + node.operator + print(node.right);
      case "call":
        return `${node.name}(${node.args.map(print).join(",")})`;
      case "group":
        return node.percent && node.inner.kind === "binary" ? `${print(node.inner.left)}%` : `(${print(node.inner)})`;
    }
  };
  return print(expression);
}

/** @example printReference({ row: 2, col: 1, fixedRow: true, fixedCol: false }) // "A$2" */
export function printReference({ row, col, fixedRow, fixedCol }: CellReference): string {
  return `${fixedCol ? "$" : ""}${columnLetter(col)}${fixedRow ? "$" : ""}${row}`;
}
