import type { BinaryOperator } from "./ast.ts";
import { compare, finite, limitText, toNumber, toText } from "./convert.ts";
import { isError, type CellValue } from "./values.ts";

/** Calcula um operador. Um erro em qualquer lado passa adiante. */
export function applyOperator(operator: BinaryOperator, left: CellValue, right: CellValue): CellValue {
  if (isError(left)) return left;
  if (isError(right)) return right;

  switch (operator) {
    case "&":
      return limitText(toText(left) + toText(right));
    case "=":
      return compare(left, right) === 0;
    case "<>":
      return compare(left, right) !== 0;
    case "<":
      return compare(left, right) < 0;
    case "<=":
      return compare(left, right) <= 0;
    case ">":
      return compare(left, right) > 0;
    case ">=":
      return compare(left, right) >= 0;
  }

  const a = toNumber(left);
  if (isError(a)) return a;
  const b = toNumber(right);
  if (isError(b)) return b;

  switch (operator) {
    case "+":
      return finite(a + b);
    case "-":
      return finite(a - b);
    case "*":
      return finite(a * b);
    case "/":
      return b === 0 ? { error: "#DIV/0!" } : finite(a / b);
    case "^":
      if (a === 0 && b === 0) return { error: "#NUM!" };
      if (a === 0 && b < 0) return { error: "#DIV/0!" };
      return finite(a ** b);
  }
}
