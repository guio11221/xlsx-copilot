import { aggregate, combine, type AggregateItem } from "./aggregate.ts";
import type { Expression } from "./ast.ts";
import { aggregateIf, countBlank, countIf, type Condition } from "./conditional.ts";
import { compare, finite, round, toBoolean, toNumber, toText } from "./convert.ts";
import { addMonths, addWorkdays, countWorkdays, createDate, createTime, dateDifference, datePart, endOfMonth, isoWeekNumber, now, readDateText, readHolidays, timePart, today, weekday, weekNumber, yearFraction } from "./date-functions.ts";
import { convertRate, depreciation, futureValue, interestRate, netPresentValue, payment, paymentPart, periodCount, presentValue, returnRate } from "./finance.ts";
import { acceptsRange, ELEMENTWISE_FUNCTIONS, type FunctionName } from "./functions.ts";
import { indexCell, lookupSorted, lookupTable, matchPosition, xlookup, xmatch } from "./lookup.ts";
import { combinations, commonNumber, factorial, logarithm, nextParity, randomBetween, toMultiple, truncate } from "./math-functions.ts";
import { applyOperator } from "./operators.ts";
import { viewCells, viewComputed, viewValue, type CellReader, type RangeView } from "./range-view.ts";
import { deviation, geometricMean, median, mode, nth, numbersOf, percentile, product, rank, relate, sumProduct } from "./statistics.ts";
import { capitalize, characterOf, codeOf, findText, joinText, readValue, repeat, replaceAt, substitute, writeText } from "./text-functions.ts";
import { isError, type CellError, type CellValue } from "./values.ts";

const NO_CELLS: CellReader = { at: () => null, within: () => [], lastRow: 0 };

/** Lugar de uma aba que não existe: qualquer leitura dá erro. */
export const MISSING_SHEET: CellReader = {
  at: () => ({ error: "#REF!" }),
  within: ({ row, col }) => [{ row, col, value: { error: "#REF!" } }],
  lastRow: 0,
};

/** Onde a fórmula está, para ROW e COLUMN. */
export interface FormulaPlace {
  row: number;
  col: number;
  /** A coluna da aba em que fica uma coluna da tabela. */
  colOf?: (key: string) => number;
}

/**
 * Calcula uma fórmula imitando o Excel.
 *
 * O resultado aparece na prévia da IDE e é gravado no arquivo, para programas
 * que não recalculam fórmulas. O Excel refaz a conta ao abrir.
 *
 * @param valueOf devolve o valor de uma coluna na linha atual da tabela.
 * @param cellsOf devolve as células de uma aba. Sem nome, é a aba da fórmula.
 */
export function evaluate(
  expression: Expression,
  valueOf: (key: string) => CellValue,
  cellsOf: (sheet: string | undefined) => CellReader = () => NO_CELLS,
  place: FormulaPlace = { row: 1, col: 1 },
): CellValue {
  const run = (node: Expression): CellValue => {
    switch (node.kind) {
      case "number":
      case "string":
      case "boolean":
        return node.value;
      case "column":
        return valueOf(node.key);
      case "cell":
        return cellsOf(node.sheet).at(node.ref.row, node.ref.col);
      case "range":
        // A leitura da fórmula já impede intervalos fora das funções.
        return { error: "#VALUE!" };
      case "error":
        return { error: node.error };
      case "empty":
        return null;
      case "group":
        return run(node.inner);
      case "unary": {
        // No Excel o "+" não converte nada: +"abc" continua sendo "abc".
        if (node.operator === "+") return run(node.operand);
        const value = toNumber(run(node.operand));
        return typeof value === "number" ? -value : value;
      }
      case "binary":
        return applyOperator(node.operator, run(node.left), run(node.right));
      case "call":
        return call(node.name, node.args);
    }
  };

  /** O intervalo de um argumento. Uma célula ou um valor sozinho vale por um intervalo de uma célula. */
  const openRange = (node: Expression): RangeView | CellError => {
    if (node.kind === "group" && !node.percent) return openRange(node.inner);
    if (node.kind === "error") return { error: node.error };
    if (node.kind !== "range" && node.kind !== "cell") return viewValue(run(node));
    const cells = cellsOf(node.sheet);
    if (cells === MISSING_SHEET) return { error: "#REF!" };
    return node.kind === "range" ? viewCells(cells, node.from, node.to) : viewCells(cells, node.ref, node.ref);
  };

  /**
   * Uma conta com intervalos, feita célula a célula, como `(A1:A9="x")*B1:B9`. Uma
   * lista de uma só linha ou coluna se repete para acompanhar a outra.
   */
  const openArray = (node: Expression): RangeView | CellError => {
    switch (node.kind) {
      case "group":
        return openArray(node.inner);
      case "unary":
        return combineArrays([node.operand], ([operand]) => run({ ...node, operand: literal(operand!) }));
      case "binary":
        return combineArrays([node.left, node.right], ([left, right]) => applyOperator(node.operator, left!, right!));
      case "call": {
        const { name, args } = node;
        if (!ELEMENTWISE_FUNCTIONS.has(name)) return openRange(node);
        if (name === "ROW" || name === "COLUMN") return openPositions(name, args[0]);
        // Em COUNTIF(A1:A9,A1:A9), o primeiro intervalo é usado inteiro, e o segundo, um critério por vez.
        const single = args.flatMap((arg, index) => (acceptsRange(name, index) || arg.kind === "empty" ? [] : [index]));
        return combineArrays(single.map((index) => args[index]!), (values) =>
          call(name, args.map((arg, index) => (single.includes(index) ? literal(values[single.indexOf(index)]!) : arg))),
        );
      }
      default:
        return openRange(node);
    }
  };

  const combineArrays = (nodes: Expression[], compute: (values: CellValue[]) => CellValue): RangeView | CellError => {
    const arrays: RangeView[] = [];
    for (const node of nodes) {
      const array = openArray(node);
      if (!("filled" in array)) return array;
      arrays.push(array);
    }
    const rows = Math.max(1, ...arrays.map((array) => array.rows));
    const cols = Math.max(1, ...arrays.map((array) => array.cols));
    const valueAt = (array: RangeView, row: number, col: number): CellValue => {
      const [atRow, atCol] = [array.rows === 1 ? 0 : row, array.cols === 1 ? 0 : col];
      return atRow < array.rows && atCol < array.cols ? array.at(atRow, atCol) : { error: "#N/A" };
    };
    const at = (row: number, col: number) => compute(arrays.map((array) => valueAt(array, row, col)));
    if (rows === 1 && cols === 1) return viewValue(at(0, 0));
    // Onde a lista menor acaba, o resultado muda. Uma de uma linha só se repete, e não conta.
    const used = arrays.map((array) => (array.rows === 1 ? 0 : array.rows < rows ? Math.max(array.usedRows, array.rows) : array.usedRows));
    return viewComputed(rows, cols, Math.max(rows === 1 ? 1 : 0, ...used), at);
  };

  const openPositions = (name: "ROW" | "COLUMN", arg: Expression | undefined): RangeView | CellError => {
    const node = arg && withoutGroup(arg);
    if (node?.kind !== "range") return viewValue(position(name, arg));
    const { from, to } = node;
    if (cellsOf(node.sheet) === MISSING_SHEET) return { error: "#REF!" };
    const rows = to.row - from.row + 1;
    return name === "ROW" ? viewComputed(rows, 1, rows, (row) => from.row + row) : viewComputed(1, to.col - from.col + 1, 1, (_, col) => from.col + col);
  };

  /** ROW e COLUMN de uma célula, ou da própria fórmula. De um intervalo, vale o começo. */
  const position = (name: "ROW" | "COLUMN", arg: Expression | undefined): CellValue => {
    const node = arg && withoutGroup(arg);
    const { row, col } =
      node?.kind === "cell" ? node.ref :
      node?.kind === "range" ? node.from :
      node?.kind === "column" ? { row: place.row, col: place.colOf?.(node.key) ?? place.col } :
      place;
    if (node?.kind === "error") return { error: node.error };
    if ((node?.kind === "cell" || node?.kind === "range") && cellsOf(node.sheet) === MISSING_SHEET) return { error: "#REF!" };
    return name === "ROW" ? row : col;
  };

  /** Abre vários intervalos e só segue se nenhum apontar para algo que não existe. */
  const withRanges = (args: Expression[], compute: (...ranges: RangeView[]) => CellValue): CellValue => {
    const ranges: RangeView[] = [];
    for (const arg of args) {
      const range = openRange(arg);
      if (!("filled" in range)) return range;
      ranges.push(range);
    }
    return compute(...ranges);
  };

  /** Argumentos em pares: intervalo e critério. */
  const withConditions = (args: Expression[], compute: (conditions: Condition[]) => CellValue): CellValue =>
    withRanges(args.filter((_, index) => index % 2 === 0), (...ranges) =>
      compute(ranges.map((range, index) => ({ range, criterion: run(args[index * 2 + 1]!) }))),
    );

  /** SUMIF e AVERAGEIF: do intervalo a calcular, o Excel usa só o canto; o tamanho é o do primeiro. */
  const singleCondition = (name: "SUM" | "AVERAGE", [tested, criterion, target]: Expression[]): CellValue =>
    withRanges([tested!, target ?? tested!], (range, summed) =>
      aggregateIf(name, summed!.resize(range!.rows, range!.cols), [{ range: range!, criterion: run(criterion!) }]),
    );

  const items = (args: Expression[]): AggregateItem[] =>
    args.flatMap((arg) =>
      arg.kind === "range"
        ? Array.from(cellsOf(arg.sheet).within(arg.from, arg.to), ({ value }) => ({ value, isCell: true }))
        : [{ value: run(arg), isCell: isCellReference(arg) }],
    );

  /** Os números na ordem de leitura, da esquerda para a direita e de cima para baixo. */
  const inOrder = (args: Expression[]): AggregateItem[] =>
    args.flatMap((arg) =>
      arg.kind === "range"
        ? [...cellsOf(arg.sheet).within(arg.from, arg.to)].sort((a, b) => a.row - b.row || a.col - b.col).map(({ value }) => ({ value, isCell: true }))
        : items([arg]),
    );

  const withSeries = (args: Expression[], compute: (numbers: number[]) => CellValue): CellValue => {
    const numbers = numbersOf(inOrder(args));
    return Array.isArray(numbers) ? compute(numbers) : numbers;
  };

  /** SUBTOTAL: só as linhas à vista, sem contar outros subtotais. */
  const subtotal = (code: number, args: Expression[]): CellValue => {
    // A partir de 101, ignora também as linhas escondidas à mão.
    const name = SUBTOTALS[(code > 100 ? code - 100 : code) - 1];
    if (!name) return { error: "#VALUE!" };
    const shown = args.flatMap((arg) => {
      const node = withoutGroup(arg);
      if (node.kind !== "range" && node.kind !== "cell") return items([node]);
      const cells = cellsOf(node.sheet);
      const [from, to] = node.kind === "range" ? [node.from, node.to] : [node.ref, node.ref];
      return Array.from(cells.within(from, to))
        .filter(({ row, col }) => !cells.isHidden?.(row, code > 100) && !cells.isSubtotal?.(row, col))
        .map(({ value }) => ({ value, isCell: true }));
    });
    return summarize(name, shown);
  };

  /** Calcula os argumentos como números e só segue se nenhum for erro. */
  const withNumbers = (args: Expression[], compute: (...numbers: number[]) => CellValue): CellValue => {
    const numbers: number[] = [];
    for (const arg of args) {
      const number = toNumber(run(arg));
      if (isError(number)) return number;
      numbers.push(number);
    }
    return compute(...numbers);
  };

  const withText = (arg: Expression, compute: (text: string) => CellValue): CellValue => {
    const value = run(arg);
    return isError(value) ? value : compute(toText(value));
  };

  const withTexts = (args: Expression[], compute: (...texts: string[]) => CellValue): CellValue => {
    const texts: string[] = [];
    for (const arg of args) {
      const value = run(arg);
      if (isError(value)) return value;
      texts.push(toText(value));
    }
    return compute(...texts);
  };

  /** Um argumento opcional. Ausente ou em branco, vale o padrão. */
  const orDefault = (arg: Expression | undefined, value: number): Expression =>
    !arg || arg.kind === "empty" ? { kind: "number", value } : arg;

  /** Funções de data ignoram a parte quebrada dos números, que seria a hora ou uma fração de mês. */
  const withWholes = (args: Expression[], compute: (...numbers: number[]) => CellValue): CellValue =>
    withNumbers(args, (...numbers) => compute(...numbers.map(Math.trunc)));

  const withHolidays = (arg: Expression | undefined, compute: (holidays: number[]) => CellValue): CellValue => {
    const range = arg ? openRange(arg) : null;
    if (range && !("filled" in range)) return range;
    const holidays = readHolidays(range);
    return Array.isArray(holidays) ? compute(holidays) : holidays;
  };

  /** LEFT, RIGHT e MID: recorta um texto com quantidades vindas de outros argumentos. */
  const slice = (arg: Expression, amounts: Expression[], cut: (text: string, ...amounts: number[]) => string): CellValue =>
    withText(arg, (text) =>
      withNumbers(amounts, (...numbers) =>
        numbers.some((number) => number < 0) ? { error: "#VALUE!" } : cut(text, ...numbers.map(Math.trunc)),
      ),
    );

  const call = (name: FunctionName, args: Expression[]): CellValue => {
    const [first, second, third, fourth] = args as [Expression, Expression, Expression, Expression?];
    switch (name) {
      case "SUM":
      case "AVERAGE":
      case "COUNT":
      case "COUNTA":
      case "MIN":
      case "MAX":
        return aggregate(name, items(args));
      case "IF": {
        const test = toBoolean(run(first));
        if (isError(test)) return test;
        // Só o lado escolhido é calculado: IF({qtd}=0, 0, {total}/{qtd}) não pode dar erro.
        if (test) return run(second);
        return args.length > 2 ? run(third) : false;
      }
      case "IFERROR": {
        const value = run(first);
        return isError(value) ? run(second) : value;
      }
      case "IFNA": {
        const value = run(first);
        return isNotAvailable(value) ? run(second) : value;
      }
      case "IFS":
        for (let index = 0; index < args.length; index += 2) {
          const test = toBoolean(run(args[index]!));
          if (isError(test)) return test;
          if (test) return run(args[index + 1]!);
        }
        return { error: "#N/A" };
      case "AND":
      case "OR":
      case "XOR":
        return combine(name, items(args));
      case "SWITCH": {
        const value = run(first);
        if (isError(value)) return value;
        for (let index = 1; index + 1 < args.length; index += 2) {
          const candidate = run(args[index]!);
          if (isError(candidate)) return candidate;
          if (compare(value, candidate) === 0) return run(args[index + 1]!);
        }
        // Um argumento que sobra depois dos pares é o valor para quando nenhum serve.
        return args.length % 2 === 0 ? run(args.at(-1)!) : { error: "#N/A" };
      }
      case "NOT": {
        const value = toBoolean(run(first));
        return isError(value) ? value : !value;
      }
      case "ROUND":
        return withNumbers(args, (value, digits) => round(value!, Math.trunc(digits!)));
      case "ABS":
        return withNumbers(args, (value) => Math.abs(value!));
      case "INT":
        return withNumbers(args, (value) => Math.floor(value!));
      case "MOD":
        // O resultado tem o sinal do divisor, diferente do % do JavaScript.
        return withNumbers(args, (value, divisor) =>
          divisor === 0 ? { error: "#DIV/0!" } : finite(value! - divisor! * Math.floor(value! / divisor!)),
        );
      case "CONCATENATE":
        return args.reduce<CellValue>((text, arg) => applyOperator("&", text, run(arg)), "");
      case "LEN":
        return withText(first, (text) => text.length);
      case "UPPER":
        return withText(first, (text) => text.toUpperCase());
      case "LOWER":
        return withText(first, (text) => text.toLowerCase());
      case "TRIM":
        return withText(first, (text) => text.replace(/ +/g, " ").replace(/^ | $/g, ""));
      case "LEFT":
        return slice(first, args.slice(1), (text, amount = 1) => text.slice(0, amount));
      case "RIGHT":
        return slice(first, args.slice(1), (text, amount = 1) => (amount === 0 ? "" : text.slice(-amount)));
      case "MID":
        return withNumbers([second], (start) =>
          start! < 1 ? { error: "#VALUE!" } : slice(first, [second, third], (text, from, amount) => text.slice(from! - 1, from! - 1 + amount!)),
        );
      case "SUMIF":
        return singleCondition("SUM", args);
      case "AVERAGEIF":
        return singleCondition("AVERAGE", args);
      case "COUNTIF":
      case "COUNTIFS":
        return withConditions(args, countIf);
      case "SUMIFS":
      case "AVERAGEIFS":
      case "MAXIFS":
      case "MINIFS": {
        const aggregation = ({ SUMIFS: "SUM", AVERAGEIFS: "AVERAGE", MAXIFS: "MAX", MINIFS: "MIN" } as const)[name];
        return withRanges([first], (range) => withConditions(args.slice(1), (conditions) => aggregateIf(aggregation, range!, conditions)));
      }
      case "COUNTBLANK":
        return withRanges([first], (range) => countBlank(range!));

      case "VLOOKUP":
      case "HLOOKUP": {
        const approximate = fourth ? toBoolean(run(fourth)) : true;
        if (isError(approximate)) return approximate;
        return withRanges([second], (table) =>
          withWholes([third], (number) => lookupTable(name === "VLOOKUP" ? "col" : "row", run(first), table!, number!, approximate)),
        );
      }
      case "MATCH":
        return withRanges([second], (range) => withWholes([third ?? { kind: "number", value: 1 }], (mode) => matchPosition(run(first), range!, mode!)));
      case "INDEX":
        return withRanges([first], (range) =>
          withWholes(args.slice(1), (row, col) => indexCell(range!, row!, col ?? null)),
        );
      case "XLOOKUP":
        return withRanges([second, third], (where, results) =>
          withWholes([orDefault(args[4], 0), orDefault(args[5], 1)], (match, search) => {
            const found = xlookup(run(first), where!, results!, { match: match!, search: search! });
            if (found) return found.value;
            return fourth && fourth.kind !== "empty" ? run(fourth) : { error: "#N/A" };
          }),
        );

      case "XMATCH":
        return withRanges([second], (range) =>
          withWholes([orDefault(third, 0), orDefault(fourth, 1)], (match, search) => xmatch(run(first), range!, { match: match!, search: search! })),
        );
      case "LOOKUP": {
        const where = openArray(second);
        if (!("filled" in where)) return where;
        const results = args[2] ? openArray(args[2]) : null;
        if (results && !("filled" in results)) return results;
        return lookupSorted(run(first), where, results);
      }
      case "CHOOSE":
        return withWholes([first], (at) => (at! >= 1 && at! < args.length ? run(args[at!]!) : { error: "#VALUE!" }));
      case "ROW":
      case "COLUMN":
        return position(name, args[0]);
      case "ROWS":
      case "COLUMNS":
        return withRanges([first], ({ rows, cols } = viewValue(null)) => (name === "ROWS" ? rows : cols));

      case "MEDIAN":
        return median(items(args));
      case "PRODUCT":
      case "STDEV":
      case "STDEVP":
      case "VAR":
      case "VARP":
        return summarize(name, items(args));
      case "STDEV.S":
        return summarize("STDEV", items(args));
      case "STDEV.P":
        return summarize("STDEVP", items(args));
      case "VAR.S":
        return summarize("VAR", items(args));
      case "VAR.P":
        return summarize("VARP", items(args));
      case "MODE":
      case "MODE.SNGL":
        return mode(inOrder(args));
      case "PERCENTILE":
      case "PERCENTILE.INC":
        return withNumbers([second], (part) => percentile(items([first]), part!));
      case "QUARTILE":
      case "QUARTILE.INC":
        return withWholes([second], (quarter) => percentile(items([first]), quarter! / 4));
      case "GEOMEAN":
        return geometricMean(items(args));
      case "CORREL":
      case "SLOPE":
      case "INTERCEPT":
        return withRanges([first, second], (ys, xs) => relate(name, ys!, xs!));
      case "FORECAST":
        return withNumbers([first], (at) => withRanges([second, third], (ys, xs) => relate(name, ys!, xs!, at)));
      case "SUMSQ":
        return withSeries(args, (numbers) => finite(numbers.reduce((sum, number) => sum + number * number, 0)));
      case "LARGE":
      case "SMALL":
        return withNumbers([second], (position) => nth(name, items([first]), position!));
      case "RANK":
      case "RANK.EQ":
        return withNumbers([first, orDefault(third, 0)], (value, ascending) => rank(value!, items([second]), ascending !== 0));
      case "SUMPRODUCT": {
        const arrays: RangeView[] = [];
        for (const arg of args) {
          const array = openArray(arg);
          if (!("filled" in array)) return array;
          arrays.push(array);
        }
        return sumProduct(arrays);
      }
      case "SUBTOTAL":
        return withWholes([first], (code) => subtotal(code!, args.slice(1)));
      case "ROUNDUP":
      case "ROUNDDOWN":
        return withNumbers(args, (value, digits) => round(value!, Math.trunc(digits!), name === "ROUNDUP" ? Math.ceil : Math.floor));
      case "POWER":
        return applyOperator("^", run(first), run(second));
      case "SQRT":
        return withNumbers(args, (value) => (value! < 0 ? { error: "#NUM!" } : Math.sqrt(value!)));
      case "TRUNC":
        return withNumbers([first, orDefault(second, 0)], (value, digits) => truncate(value!, digits!));
      case "CEILING":
      case "FLOOR":
      case "MROUND":
        return withNumbers(args, (value, multiple) => toMultiple(name, value!, multiple!));
      case "EVEN":
      case "ODD":
        return withNumbers(args, (value) => nextParity(name, value!));
      case "QUOTIENT":
        return withNumbers(args, (value, divisor) => (divisor === 0 ? { error: "#DIV/0!" } : finite(Math.trunc(value! / divisor!))));
      case "SIGN":
        return withNumbers(args, (value) => Math.sign(value!));
      case "EXP":
        return withNumbers(args, (value) => finite(Math.exp(value!)));
      case "LN":
        return withNumbers(args, (value) => logarithm(value!, Math.E));
      case "LOG":
        return withNumbers([first, orDefault(second, 10)], (value, base) => logarithm(value!, base!));
      case "LOG10":
        return withNumbers(args, (value) => logarithm(value!, 10));
      case "FACT":
        return withNumbers(args, (value) => factorial(value!));
      case "COMBIN":
        return withWholes(args, (total, chosen) => combinations(total!, chosen!));
      case "GCD":
      case "LCM":
        return commonNumber(name, items(args));
      case "PI":
        return Math.PI;
      case "SIN":
        return withNumbers(args, (angle) => Math.sin(angle!));
      case "COS":
        return withNumbers(args, (angle) => Math.cos(angle!));
      case "TAN":
        return withNumbers(args, (angle) => Math.tan(angle!));
      case "ASIN":
      case "ACOS":
        return withNumbers(args, (value) => (Math.abs(value!) > 1 ? { error: "#NUM!" } : name === "ASIN" ? Math.asin(value!) : Math.acos(value!)));
      case "ATAN":
        return withNumbers(args, (value) => Math.atan(value!));
      case "ATAN2":
        // No Excel, o x vem antes do y.
        return withNumbers(args, (x, y) => (x === 0 && y === 0 ? { error: "#DIV/0!" } : Math.atan2(y!, x!)));
      case "RADIANS":
        return withNumbers(args, (angle) => (angle! * Math.PI) / 180);
      case "DEGREES":
        return withNumbers(args, (angle) => finite((angle! * 180) / Math.PI));
      case "RAND":
        return Math.random();
      case "RANDBETWEEN":
        return withNumbers(args, (low, high) => randomBetween(low!, high!));

      case "IPMT":
      case "PPMT":
        return withNumbers([first, second, third, args[3]!, orDefault(args[4], 0), orDefault(args[5], 0)], (rate, period, periods, present, future, type) =>
          paymentPart(name === "IPMT" ? "interest" : "principal", rate!, period!, periods!, present!, future!, type !== 0),
        );
      case "PV":
      case "FV":
      case "NPER":
        return withNumbers([first, second, third, orDefault(fourth, 0), orDefault(args[4], 0)], (a, b, c, d, type) =>
          ({ PV: presentValue, FV: futureValue, NPER: periodCount })[name](a!, b!, c!, d!, type !== 0),
        );
      case "RATE":
        return withNumbers([first, second, third, orDefault(fourth, 0), orDefault(args[4], 0), orDefault(args[5], 0.1)], (periods, paid, present, future, type, guess) =>
          interestRate(periods!, paid!, present!, future!, type !== 0, guess!),
        );
      case "NPV":
        return withNumbers([first], (rate) => withSeries(args.slice(1), (values) => netPresentValue(rate!, values)));
      case "IRR":
        return withNumbers([orDefault(second, 0.1)], (guess) => withSeries([first], (values) => returnRate(values, guess!)));
      case "SLN":
        return withNumbers(args, (cost, salvage, life) => depreciation(cost!, salvage!, life!));
      case "EFFECT":
      case "NOMINAL":
        return withNumbers(args, (rate, periods) => convertRate(name === "EFFECT" ? "effective" : "nominal", rate!, Math.trunc(periods!)));
      case "PMT":
        return withNumbers([first, second, third, orDefault(fourth, 0), orDefault(args[4], 0)], (rate, periods, present, future, type) =>
          payment(rate!, periods!, present!, future!, type !== 0),
        );

      case "TODAY":
        return today();
      case "NOW":
        return now();
      case "TIME":
        return withWholes(args, (hours, minutes, seconds) => createTime(hours!, minutes!, seconds!));
      case "HOUR":
      case "MINUTE":
      case "SECOND":
        return withNumbers(args, (moment) => timePart(({ HOUR: "hour", MINUTE: "minute", SECOND: "second" } as const)[name], moment!));
      case "DATE":
        return withWholes(args, (year, month, day) => createDate(year!, month!, day!));
      case "YEAR":
      case "MONTH":
      case "DAY":
        return withNumbers(args, (date) => datePart(({ YEAR: "year", MONTH: "month", DAY: "day" } as const)[name], date!));
      case "DATEVALUE":
        return withText(first, readDateText);
      case "WEEKNUM":
        return withNumbers([first, orDefault(second, 1)], (date, type) => weekNumber(date!, Math.trunc(type!)));
      case "ISOWEEKNUM":
        return withNumbers(args, (date) => isoWeekNumber(date!));
      case "YEARFRAC":
        return withNumbers([first, second, orDefault(third, 0)], (start, end, basis) => yearFraction(start!, end!, Math.trunc(basis!)));
      case "WEEKDAY":
        return withNumbers([first, orDefault(second, 1)], (date, type) => weekday(date!, Math.trunc(type!)));
      case "EDATE":
        return withWholes(args, (date, months) => addMonths(date!, months!));
      case "EOMONTH":
        return withWholes(args, (date, months) => endOfMonth(date!, months!));
      case "DAYS":
        return withWholes(args, (end, start) => end! - start!);
      case "DATEDIF":
        return withNumbers([first, second], (start, end) => withText(third, (unit) => dateDifference(start!, end!, unit)));
      case "NETWORKDAYS":
        return withNumbers([first, second], (start, end) => withHolidays(third, (holidays) => countWorkdays(start!, end!, holidays)));
      case "WORKDAY":
        return withNumbers([first, second], (start, days) => withHolidays(third, (holidays) => addWorkdays(start!, Math.trunc(days!), holidays)));

      case "CONCAT":
        return joinText("", true, args.map(rangeOrValue));
      case "TEXTJOIN": {
        const ignoreEmpty = toBoolean(run(second));
        if (isError(ignoreEmpty)) return ignoreEmpty;
        return withText(first, (separator) => joinText(separator, ignoreEmpty, args.slice(2).map(rangeOrValue)));
      }
      case "TEXT": {
        const value = run(first);
        return isError(value) ? value : withText(second, (code) => writeText(value, code));
      }
      case "VALUE": {
        const value = run(first);
        return isError(value) ? value : readValue(value);
      }
      case "REPLACE":
        return withTexts([first, args[3]!], (text, replacement) =>
          withWholes([second, third], (start, count) => replaceAt(text!, start!, count!, replacement!)),
        );
      case "CLEAN":
        return withText(first, (text) => text.replace(/[\u0000-\u001f]/g, ""));
      case "CHAR":
        return withWholes(args, (code) => characterOf(code!));
      case "CODE":
        return withText(first, codeOf);
      case "SUBSTITUTE":
        return withTexts([first, second, third], (text, old, replacement) =>
          fourth
            ? withWholes([fourth], (occurrence) => substitute(text!, old!, replacement!, occurrence!))
            : substitute(text!, old!, replacement!, null),
        );
      case "FIND":
      case "SEARCH":
        return withTexts([first, second], (wanted, text) => withWholes([orDefault(third, 1)], (start) => findText(name, wanted!, text!, start!)));
      case "PROPER":
        return withText(first, capitalize);
      case "REPT":
        return withText(first, (text) => withWholes([second], (times) => repeat(text, times!)));
      case "EXACT":
        return withTexts(args, (a, b) => a === b);

      case "ISBLANK":
        return run(first) === null;
      case "ISNUMBER":
        return typeof run(first) === "number";
      case "ISTEXT":
        return typeof run(first) === "string";
      case "ISNONTEXT":
        return typeof run(first) !== "string";
      case "ISLOGICAL":
        return typeof run(first) === "boolean";
      case "ISEVEN":
      case "ISODD":
        return withWholes(args, (value) => (Math.abs(value!) % 2 === 0) === (name === "ISEVEN"));
      case "ISERR": {
        const value = run(first);
        return isError(value) && !isNotAvailable(value);
      }
      case "NA":
        return { error: "#N/A" };
      case "ISERROR":
        return isError(run(first));
      case "ISNA":
        return isNotAvailable(run(first));
    }
  };

  const rangeOrValue = (arg: Expression): RangeView | CellValue => (arg.kind === "range" ? openRange(arg) : run(arg));

  const result = run(expression);
  // Uma fórmula nunca resulta em célula vazia: ={a} com {a} vazio mostra 0.
  return result === null ? 0 : result;
}

/** Os cálculos de SUBTOTAL, pelo número. */
const SUBTOTALS = ["AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV", "STDEVP", "SUM", "VAR", "VARP"] as const;

function summarize(name: (typeof SUBTOTALS)[number], items: AggregateItem[]): CellValue {
  switch (name) {
    case "PRODUCT":
      return product(items);
    case "STDEV":
    case "STDEVP":
    case "VAR":
    case "VARP":
      return deviation(items, { isSample: !name.endsWith("P"), isRoot: name.startsWith("STDEV") });
    default:
      return aggregate(name, items);
  }
}

const withoutGroup = (node: Expression): Expression => (node.kind === "group" && !node.percent ? withoutGroup(node.inner) : node);

/** Um valor já calculado, de volta ao papel de argumento. */
function literal(value: CellValue): Expression {
  if (value === null) return { kind: "empty" };
  if (isError(value)) return { kind: "error", error: value.error };
  if (typeof value === "string") return { kind: "string", value };
  return typeof value === "number" ? { kind: "number", value } : { kind: "boolean", value };
}

const isNotAvailable = (value: CellValue): boolean => isError(value) && value.error === "#N/A";

/** Se o valor vem direto de uma célula. INDEX e XLOOKUP devolvem a célula encontrada, e não uma cópia. */
function isCellReference(node: Expression): boolean {
  if (node.kind === "call") return node.name === "INDEX" || node.name === "XLOOKUP";
  return node.kind === "column" || node.kind === "cell" || (node.kind === "group" && isCellReference(node.inner));
}
