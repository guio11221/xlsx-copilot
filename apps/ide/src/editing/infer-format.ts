import { parseFormula, referencedRanges, type Expression, type FunctionName, type NumericFormat, type Position } from "@xlsx-copilot/core";
import { pickFormat } from "../document/clip.ts";

type FormatReader = (position: Position, sheet: string | undefined) => NumericFormat | undefined;

const EVERY = (args: Expression[]) => args;
const FIRST = (args: Expression[]) => args.slice(0, 1);

/** SUMIF e AVERAGEIF: sem o terceiro argumento, somam o próprio intervalo testado. */
const SUMMED = (args: Expression[]) => [args[2] ?? args[0]!];

/** Funções cujo resultado está na mesma unidade de alguns argumentos, e quais são eles. */
const KEEPS_UNIT: Partial<Record<FunctionName, (args: Expression[]) => Expression[]>> = {
  SUM: EVERY, AVERAGE: EVERY, MIN: EVERY, MAX: EVERY, MEDIAN: EVERY, IFERROR: EVERY, IFNA: EVERY,
  ROUND: FIRST, ROUNDUP: FIRST, ROUNDDOWN: FIRST, ABS: FIRST, LARGE: FIRST, SMALL: FIRST,
  SUMIFS: FIRST, AVERAGEIFS: FIRST, MAXIFS: FIRST, MINIFS: FIRST,
  IF: (args) => args.slice(1),
  SUMIF: SUMMED,
  AVERAGEIF: SUMMED,
  XLOOKUP: (args) => args.slice(2, 3),
};

const DATE_FUNCTIONS: ReadonlySet<FunctionName> = new Set(["TODAY", "DATE", "EDATE", "EOMONTH", "WORKDAY"]);

/**
 * Formato para uma fórmula nova em uma célula sem formato: a soma de valores em
 * reais já aparece em reais. `null` quando não dá para ter certeza.
 */
export function inferFormat(formula: string, formatAt: FormatReader): NumericFormat | null {
  let expression;
  try {
    expression = parseFormula(formula, { references: "cell" });
  } catch {
    return null;
  }
  if (isDate(expression, formatAt)) return { type: "date" };
  const found = collectFormats(expression, formatAt);
  if (!found) return null;
  const { formats, hasArithmetic } = found;
  const currency = formats.find(({ type }) => type === "currency");
  if (currency) return pickFormat(currency);
  const [first] = formats;
  // Porcentagem vezes número não é porcentagem, e data menos data são dias.
  if (!first || (hasArithmetic && (first.type === "date" || first.type === "percent"))) return null;
  return pickFormat(first);
}

/** Datas somadas a dias continuam datas: `HOJE()+30`. */
function isDate(node: Expression, formatAt: FormatReader): boolean {
  switch (node.kind) {
    case "call":
      return DATE_FUNCTIONS.has(node.name);
    case "cell":
      return formatAt(node.ref, node.sheet)?.type === "date";
    case "group":
      return !node.percent && isDate(node.inner, formatAt);
    case "binary": {
      const [left, right] = [isDate(node.left, formatAt), isDate(node.right, formatAt)];
      return node.operator === "+" ? left !== right : node.operator === "-" && left && !right;
    }
    default:
      return false;
  }
}

/** Os formatos das células que dão a unidade do resultado, ou `null` se a conta muda de unidade. */
function collectFormats(expression: Expression, formatAt: FormatReader): { formats: NumericFormat[]; hasArithmetic: boolean } | null {
  const formats: NumericFormat[] = [];
  let hasArithmetic = false;
  const visit = (node: Expression): boolean => {
    switch (node.kind) {
      case "call": {
        const pick = KEEPS_UNIT[node.name];
        return pick !== undefined && pick(node.args).every(visit);
      }
      case "binary":
        hasArithmetic = true;
        // Dividir reais por reais dá uma proporção, e comparar dá verdadeiro ou falso.
        return ["+", "-", "*"].includes(node.operator) && visit(node.left) && visit(node.right);
      case "unary":
        return visit(node.operand);
      case "group":
        // 10% de um valor em reais continua em reais.
        return node.percent ? true : visit(node.inner);
      case "cell":
      case "range":
        for (const { from, to, sheet } of referencedRanges(node)) {
          const format = formatAt(from, sheet) ?? formatAt(to, sheet);
          if (format) formats.push(format);
        }
        return true;
      default:
        return true;
    }
  };
  return visit(expression) ? { formats, hasArithmetic } : null;
}
