import type { FunctionName } from "./functions.ts";
import type { ErrorCode } from "./values.ts";

/** Endereço em uma fórmula. O `$` mantém a parte fixa ao copiar. */
export interface CellReference {
  row: number;
  col: number;
  fixedRow: boolean;
  fixedCol: boolean;
}

export type BinaryOperator = "+" | "-" | "*" | "/" | "^" | "&" | "=" | "<>" | "<" | "<=" | ">" | ">=";

/** Fórmula já interpretada, em forma de árvore. */
export type Expression =
  | { kind: "number"; value: number }
  | { kind: "string"; value: string }
  | { kind: "boolean"; value: boolean }
  /** `{chave}`: o valor de outra coluna na mesma linha. */
  | { kind: "column"; key: string }
  /** `B2`: uma célula. Sem `sheet`, é da mesma aba da fórmula. */
  | { kind: "cell"; ref: CellReference; sheet?: string }
  /** `B2:C10`. Só aparece como argumento de função. */
  | { kind: "range"; from: CellReference; to: CellReference; sheet?: string }
  /** `#REF!`: um endereço que deixou de existir. */
  | { kind: "error"; error: ErrorCode }
  /** Argumento deixado em branco, como o do meio em `IF(A1,,1)`. */
  | { kind: "empty" }
  | { kind: "unary"; operator: "+" | "-"; operand: Expression }
  | { kind: "binary"; operator: BinaryOperator; left: Expression; right: Expression }
  | { kind: "call"; name: FunctionName; args: Expression[] }
  /** Parênteses do usuário. São mantidos para a fórmula sair como foi escrita. */
  | { kind: "group"; inner: Expression; percent?: true };

/** Percorre a fórmula inteira, chamando `visit` em cada parte. */
export function walk(expression: Expression, visit: (node: Expression) => void): void {
  visit(expression);
  switch (expression.kind) {
    case "unary":
      return walk(expression.operand, visit);
    case "binary":
      walk(expression.left, visit);
      return walk(expression.right, visit);
    case "call":
      return expression.args.forEach((arg) => walk(arg, visit));
    case "group":
      return walk(expression.inner, visit);
  }
}

/** Chaves das colunas citadas na fórmula, sem repetição. */
export function referencedColumns(expression: Expression): Set<string> {
  const keys = new Set<string>();
  walk(expression, (node) => {
    if (node.kind === "column") keys.add(node.key);
  });
  return keys;
}
