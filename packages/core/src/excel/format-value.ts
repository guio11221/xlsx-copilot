import { datePartsOf } from "./dates.ts";
import { GENERAL, parseFormatCode, type FormatCode, type FormatSection, type FormatToken } from "./format-code.ts";

/** O que uma célula mostra. */
export interface FormattedValue {
  text: string;
  /** Cor pedida pelo próprio formato, como `[Red]` nos negativos. */
  color?: string;
  /** Lugar do texto em que `char` se repete até a célula ficar cheia. */
  fill?: { at: number; char: string };
}

/** O que o Excel mostra quando o número não é uma data possível: a célula cheia de `#`. */
export const IMPOSSIBLE_DATE = "########";

/**
 * Escreve um valor com um código de formato, como o Excel em português: vírgula
 * decimal, ponto nos milhares e nomes de meses em português.
 *
 * @example formatValue(1234.5, "#,##0.00").text // "1.234,50"
 */
export function formatValue(value: number | string, code: string): FormattedValue {
  const format = parseFormatCode(code);
  if (typeof value === "string") {
    if (!format?.text) return { text: value };
    return finish(format.text, format.text.tokens.map((token) => (token.kind === "text" || token.kind === "general" ? value : literal(token))));
  }
  if (!format) return { text: formatGeneral(value) };
  const chosen = chooseSection(format, value);
  if (!chosen) return { text: IMPOSSIBLE_DATE };
  const { section, showsMinus } = chosen;
  if (section.type === "date") {
    const parts = value < 0 ? null : writeDate(section, value);
    return parts ? finish(section, parts) : { text: IMPOSSIBLE_DATE };
  }
  const shown = finish(section, writeNumber(section, Math.abs(value)));
  if (!showsMinus || section.tokens.length === 0) return shown;
  return { ...shown, text: `-${shown.text}`, ...(shown.fill && { fill: { ...shown.fill, at: shown.fill.at + 1 } }) };
}

/** O formato Geral: o que couber em 11 caracteres, e potência de 10 se o número for grande ou pequeno demais. */
export function formatGeneral(value: number): string {
  const size = Math.abs(value);
  if (size === 0) return "0";
  const integers = size < 1 ? 1 : Math.floor(Math.log10(size)) + 1;
  const short = Number(value.toFixed(Math.max(10 - integers, 0)));
  if (size >= 1e11 || (size < 1e-4 && short !== value)) {
    return value.toExponential(5).replace(/\.?0*e/, "E").replace(".", ",").replace(/(?<=E[+-])(?=\d$)/, "0");
  }
  const text = String(short);
  return (text.includes("e") ? short.toFixed(9).replace(/0+$/, "") : text).replace(".", ",");
}

/** Escolhe a parte do código que vale para o número, e se o sinal de menos fica por nossa conta. */
function chooseSection({ numbers }: FormatCode, value: number): { section: FormatSection; showsMinus: boolean } | null {
  const [first, second, third] = numbers as [FormatSection, FormatSection?, FormatSection?];
  const isNegative = value < 0;
  if (!first.condition && !second?.condition) {
    if (isNegative && second) return { section: second, showsMinus: false };
    if (value === 0 && third) return { section: third, showsMinus: false };
    return { section: first, showsMinus: isNegative };
  }
  const chosen = [first, second].find((section, index) => section && (section.condition ? matches(section.condition, value) : index === 0 ? value > 0 : isNegative && third !== undefined));
  const section = chosen ?? third ?? (second?.condition ? undefined : second);
  if (!section) return numbers.length === 1 ? { section: GENERAL, showsMinus: isNegative } : null;
  // Só a parte que existe para os negativos dispensa o sinal. Com uma condição, ele aparece.
  const isForNegatives = section === second && !section.condition && third !== undefined;
  return { section, showsMinus: isNegative && !isForNegatives };
}

function matches({ operator, value: limit }: NonNullable<FormatSection["condition"]>, value: number): boolean {
  switch (operator) {
    case "<": return value < limit;
    case "<=": return value <= limit;
    case ">": return value > limit;
    case ">=": return value >= limit;
    case "=": return value === limit;
    default: return value !== limit;
  }
}

/** Junta os pedaços e anota onde fica o preenchimento. */
function finish({ tokens, color }: FormatSection, parts: readonly string[]): FormattedValue {
  const at = tokens.findIndex(({ kind }) => kind === "fill");
  const filler = tokens[at];
  return {
    text: parts.join(""),
    ...(color && { color }),
    ...(filler?.kind === "fill" && { fill: { at: parts.slice(0, at).join("").length, char: filler.char } }),
  };
}

function literal(token: FormatToken): string {
  if (token.kind === "literal") return token.text;
  return token.kind === "percent" ? "%" : token.kind === "slash" ? "/" : "";
}

function writeNumber(section: FormatSection, value: number): string[] {
  const { type, tokens, layout } = section;
  switch (type) {
    case "general":
      return tokens.map((token) => (token.kind === "general" ? formatGeneral(value) : literal(token)));
    case "scientific":
      return writeScientific(section, value);
    case "fraction":
      return writeFraction(section, value);
    case "number": {
      const { whole, fraction } = digitsOf(value, layout.shift, countDecimals(tokens));
      return placeDigits(tokens, whole, fraction, layout.grouped);
    }
    default:
      return tokens.map(literal);
  }
}

function countDecimals(tokens: readonly FormatToken[]): number {
  const point = tokens.findIndex(({ kind }) => kind === "point");
  return point < 0 ? 0 : tokens.slice(point).filter(({ kind }) => kind === "digit").length;
}

/**
 * Os algarismos de um número já arredondado. Trabalha sobre os 15 que o Excel
 * guarda, em texto: multiplicar e dividir traria erro binário, e 1,005 com duas
 * casas sairia 1,00.
 *
 * @param shift quantas casas a vírgula anda para a direita
 */
function digitsOf(value: number, shift: number, decimals: number): { whole: string; fraction: string } {
  const [mantissa = "0", exponent = "0"] = value.toExponential(14).split("e");
  let digits = value === 0 ? "" : mantissa.replace(".", "");
  /** Quantos algarismos ficam antes da vírgula. Negativo se há zeros logo depois dela. */
  let point = value === 0 ? 0 : Number(exponent) + 1 + shift;
  const kept = point + decimals;
  if (kept < 0) digits = "";
  else if (kept < digits.length) {
    const roundsUp = digits[kept]! >= "5";
    digits = digits.slice(0, kept);
    if (roundsUp) {
      const next = String(BigInt(digits || "0") + 1n).padStart(kept, "0");
      if (next.length > kept) point++;
      digits = next;
    }
  }
  const whole = point > 0 ? digits.slice(0, point).padEnd(point, "0") : "";
  const fraction = (point > 0 ? digits.slice(point) : "0".repeat(-point) + digits).slice(0, decimals).padEnd(decimals, "0");
  return { whole: whole.replace(/^0+/, ""), fraction };
}

/** Põe os algarismos nos lugares marcados. Entre eles pode haver textos, como em `000"."000`. */
function placeDigits(tokens: readonly FormatToken[], whole: string, fraction: string, grouped: boolean): string[] {
  const point = tokens.findIndex(({ kind }) => kind === "point");
  const end = point < 0 ? tokens.length : point;
  const slots = tokens.flatMap(({ kind }, index) => (kind === "digit" && index < end ? [index] : []));
  const parts = tokens.map(literal);

  // Os inteiros se alinham pela direita, e os que sobram ficam no primeiro lugar.
  let place = 0;
  for (let slot = slots.length - 1; slot >= 0; slot--) {
    const token = tokens[slots[slot]!]!;
    let text = "";
    do {
      const digit = whole[whole.length - 1 - place] ?? emptyDigit(token);
      const separator = grouped && place > 0 && place % 3 === 0 && digit !== "" ? (digit === " " ? " " : ".") : "";
      text = digit + separator + text;
      place++;
    } while (slot === 0 && place < whole.length);
    parts[slots[slot]!] = text;
  }
  if (point < 0) return parts;

  parts[point] = (slots.length === 0 ? whole : "") + ",";
  // Zeros no fim só aparecem onde o código pede.
  const filled = fraction.replace(/0+$/, "").length;
  let index = 0;
  tokens.forEach((token, position) => {
    if (token.kind !== "digit" || position < point) return;
    parts[position] = index < filled ? fraction[index]! : emptyDigit(token);
    index++;
  });
  return parts;
}

const emptyDigit = (token: FormatToken): string => (token.kind !== "digit" || token.char === "#" ? "" : token.char === "?" ? " " : "0");

function writeScientific({ tokens, layout }: FormatSection, value: number): string[] {
  const at = tokens.findIndex(({ kind }) => kind === "exponent");
  const mantissa = tokens.slice(0, at);
  const power = tokens.slice(at + 1);
  const point = mantissa.findIndex(({ kind }) => kind === "point");
  const decimals = countDecimals(mantissa);
  // Com três lugares antes da vírgula, o expoente anda de três em três.
  const step = Math.max(mantissa.slice(0, point < 0 ? undefined : point).filter(({ kind }) => kind === "digit").length, 1);
  const order = value === 0 ? 0 : Number(value.toExponential(14).split("e")[1]);
  let exponent = Math.floor(order / step) * step;
  let digits = digitsOf(value, layout.shift - exponent, decimals);
  // 9,99 pode virar 10,0 ao arredondar.
  if (digits.whole.length > step) {
    exponent += step;
    digits = digitsOf(value, layout.shift - exponent, decimals);
  }
  const token = tokens[at]!;
  const sign = exponent < 0 ? "-" : token.kind === "exponent" && token.showsPlus ? "+" : "";
  return [
    ...placeDigits(mantissa, digits.whole, digits.fraction, layout.grouped),
    `E${sign}`,
    ...placeDigits(power, exponent === 0 ? "" : String(Math.abs(exponent)), "", false),
  ];
}

function writeFraction({ tokens, layout }: FormatSection, source: number): string[] {
  const value = Number((source * 10 ** layout.shift).toPrecision(15));
  const slash = tokens.findIndex(({ kind }) => kind === "slash");
  const isDigit = (token: FormatToken | undefined): boolean => token?.kind === "digit";
  const isFixed = (token: FormatToken | undefined): boolean => token?.kind === "literal" && /^\d$/.test(token.text);
  let end = slash + 1;
  while (isDigit(tokens[end]) || isFixed(tokens[end])) end++;
  let start = tokens.slice(0, slash).findLastIndex(({ kind }) => kind === "digit");
  while (isDigit(tokens[start - 1])) start--;

  const below = tokens.slice(slash + 1, end);
  // `?/8` fixa o denominador, e `?/??` pede o mais próximo com dois algarismos.
  const fixed = below.some(isFixed) ? Number(below.map((token) => (token.kind === "literal" ? token.text : token.kind === "digit" && token.char === "0" ? "0" : "")).join("")) : null;
  const hasWhole = tokens.slice(0, start).some(isDigit);
  let whole = hasWhole ? Math.floor(value) : 0;
  const [found, bottom] = fixed ? [Math.round((value - whole) * fixed), fixed] : nearestFraction(value - whole, 10 ** Math.min(below.length, 7) - 1);
  let top = found;
  if (hasWhole && top === bottom) [whole, top] = [whole + 1, 0];

  const parts = tokens.map(literal);
  if (hasWhole) placeDigits(tokens.slice(0, start), whole === 0 ? "" : String(whole), "", layout.grouped).forEach((part, index) => (parts[index] = part));
  // Um número inteiro deixa em branco o lugar da fração, para os outros continuarem alinhados.
  if (hasWhole && top === 0) {
    if (whole === 0) parts[tokens.slice(0, start).findLastIndex(isDigit)] = "0";
    for (let index = start; index < end; index++) parts[index] = " ";
    return parts;
  }
  placeDigits(tokens.slice(start, slash), top === 0 ? "0" : String(top), "", false).forEach((part, index) => (parts[start + index] = part));
  if (fixed === null) {
    // O denominador se alinha pela esquerda, encostado na barra.
    const text = String(bottom);
    below.forEach((token, index) => (parts[slash + 1 + index] = text[index] ?? (token.kind === "digit" && token.char === "?" ? " " : "")));
  } else below.forEach((_, index) => (parts[slash + 1 + index] = String(fixed)[index] ?? ""));
  return parts;
}

/** A fração mais próxima com um denominador até `limit`, por frações contínuas. */
function nearestFraction(value: number, limit: number): [number, number] {
  let [previousTop, previousBottom, top, bottom] = [0, 1, 1, 0];
  let rest = value;
  for (;;) {
    const whole = Math.floor(rest);
    const nextBottom = whole * bottom + previousBottom;
    if (nextBottom > limit) {
      // A última que cabe pode ser melhor com um pedaço do passo seguinte.
      const part = Math.floor((limit - previousBottom) / bottom);
      const other: [number, number] = [part * top + previousTop, part * bottom + previousBottom];
      return Math.abs(other[0] / other[1] - value) < Math.abs(top / bottom - value) ? other : [top, bottom];
    }
    [previousTop, previousBottom, top, bottom] = [top, bottom, whole * top + previousTop, nextBottom];
    if (rest - whole < 1e-9 || Math.abs(top / bottom - value) < 1e-14) return [top, bottom];
    rest = 1 / (rest - whole);
  }
}

const MONTHS = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
const WEEKDAYS = ["domingo", "segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado"];
const ENGLISH_MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const ENGLISH_WEEKDAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

function writeDate({ tokens, isEnglish }: FormatSection, serial: number): string[] | null {
  const shows = (unit: string) => tokens.some((token) => token.kind === "date" && token.unit === unit);
  const decimals = tokens.reduce((most, token) => (token.kind === "date" && token.unit === "fraction" ? Math.max(most, token.length) : most), 0);
  // O último pedaço à vista é arredondado, e os que não aparecem são cortados: 12:30:59 em `h:mm` é 12:30.
  // Antes disso, o arredondamento em milésimos tira o erro binário de 1/24.
  const milliseconds = Math.round(serial * 86_400_000);
  const step = shows("second") ? 1000 / 10 ** decimals : 1;
  const total = Math.round(milliseconds / step) * step;
  const day = Math.floor(total / 86_400_000);
  const seconds = Math.floor(total / 1000);
  const date = datePartsOf(day);
  if (!date) return null;
  const hasHalf = tokens.some(({ kind }) => kind === "half");
  const hour = Math.floor(seconds / 3600) % 24;
  const pad = (number: number, length: number) => String(number).padStart(length >= 2 ? 2 : 1, "0");
  // O dia 1 do Excel foi um domingo.
  const weekday = (day + 6) % 7;
  const [months, weekdays] = isEnglish ? [ENGLISH_MONTHS, ENGLISH_WEEKDAYS] : [MONTHS, WEEKDAYS];

  return tokens.map((token) => {
    if (token.kind === "half") return token.names[hour < 12 ? 0 : 1];
    if (token.kind !== "date") return literal(token);
    const { unit, length, elapsed } = token;
    if (elapsed) return String(Math.floor(seconds / { hour: 3600, minute: 60, second: 1 }[unit as "hour"])).padStart(length, "0");
    switch (unit) {
      case "year":
        return length <= 2 ? pad(date.year % 100, 2) : String(date.year);
      case "month":
        if (length <= 2) return pad(date.month, length);
        return length === 3 ? months[date.month - 1]!.slice(0, 3) : length === 5 ? months[date.month - 1]![0]! : months[date.month - 1]!;
      case "day":
        if (length <= 2) return pad(date.day, length);
        return length === 3 ? weekdays[weekday]!.slice(0, 3) : weekdays[weekday]!;
      case "hour":
        return pad(hasHalf ? hour % 12 || 12 : hour, length);
      case "minute":
        return pad(Math.floor(seconds / 60) % 60, length);
      case "second":
        return pad(seconds % 60, length);
      case "fraction":
        return `,${String(total % 1000).padStart(3, "0").slice(0, length)}`;
    }
  });
}
