import { aggregate, combine, type AggregateItem } from "./aggregate.ts";
import type { Expression } from "./ast.ts";
import { aggregateIf, countBlank, countIf, type Condition } from "./conditional.ts";
import { finite, round, toBoolean, toNumber, toText } from "./convert.ts";
import { addMonths, addWorkdays, countWorkdays, createDate, createTime, dateDifference, datePart, endOfMonth, now, readHolidays, timePart, today, weekday } from "./date-functions.ts";
import type { FunctionName } from "./functions.ts";
import { indexCell, lookupTable, matchPosition, xlookup } from "./lookup.ts";
import { applyOperator } from "./operators.ts";
import { viewCells, viewValue, type CellReader, type RangeView } from "./range-view.ts";
import { median, nth, payment, product, rank, sumProduct } from "./statistics.ts";
import { capitalize, findText, joinText, repeat, substitute, writeText } from "./text-functions.ts";
import { isError, type CellError, type CellValue } from "./values.ts";

const NO_CELLS: CellReader = { at: () => null, within: () => [], lastRow: 0 };

/** Lugar de uma aba que não existe: qualquer leitura dá erro. */
export const MISSING_SHEET: CellReader = {
  at: () => ({ error: "#REF!" }),
  within: ({ row, col }) => [{ row, col, value: { error: "#REF!" } }],
  lastRow: 0,
};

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
        return combine(name, items(args));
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

      case "MEDIAN":
        return median(items(args));
      case "PRODUCT":
        return product(items(args));
      case "LARGE":
      case "SMALL":
        return withNumbers([second], (position) => nth(name, items([first]), position!));
      case "RANK":
        return withNumbers([first, orDefault(third, 0)], (value, ascending) => rank(value!, items([second]), ascending !== 0));
      case "SUMPRODUCT":
        return withRanges(args, (...ranges) => sumProduct(ranges));
      case "ROUNDUP":
      case "ROUNDDOWN":
        return withNumbers(args, (value, digits) => round(value!, Math.trunc(digits!), name === "ROUNDUP" ? Math.ceil : Math.floor));
      case "POWER":
        return applyOperator("^", run(first), run(second));
      case "SQRT":
        return withNumbers(args, (value) => (value! < 0 ? { error: "#NUM!" } : Math.sqrt(value!)));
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

const isNotAvailable = (value: CellValue): boolean => isError(value) && value.error === "#N/A";

/** Se o valor vem direto de uma célula. INDEX e XLOOKUP devolvem a célula encontrada, e não uma cópia. */
function isCellReference(node: Expression): boolean {
  if (node.kind === "call") return node.name === "INDEX" || node.name === "XLOOKUP";
  return node.kind === "column" || node.kind === "cell" || (node.kind === "group" && isCellReference(node.inner));
}
