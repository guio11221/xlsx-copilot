import { dateToSerial, momentToSerial, type FreeCell } from "@xlsx-copilot/core";

/** Como o arquivo escreve números e datas. Só se descobre olhando vários valores. */
export interface Dialect {
  decimal: "," | ".";
  monthFirst: boolean;
}

const SYMBOL = String.raw`(?:R\$|US\$|\$|€)`;
const WITH_COMMA = new RegExp(String.raw`^${SYMBOL}?\s*[+-]?${SYMBOL}?\s*(?:\d{1,3}(?:\.\d{3})+,\d+|\d+,(?:\d{1,2}|\d{4,}))\s*%?$`);
const WITH_POINT = new RegExp(String.raw`^${SYMBOL}?\s*[+-]?${SYMBOL}?\s*(?:\d{1,3}(?:,\d{3})+\.\d+|\d+\.(?:\d{1,2}|\d{4,}))\s*%?$`);
const SHORT_DATE = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})$/;

/**
 * Descobre como o arquivo escreve números e datas.
 * @param fallback separador decimal, se nenhum valor servir de prova: `1.234` tanto pode ser mil como um
 */
export function detectDialect(values: Iterable<string>, fallback: Dialect["decimal"]): Dialect {
  let commas = 0;
  let points = 0;
  let dayFirst = false;
  let monthFirst = false;
  for (const value of values) {
    const text = value.trim();
    if (WITH_COMMA.test(text)) commas++;
    else if (SHORT_DATE.test(text)) {
      const [, first, second] = SHORT_DATE.exec(text)!;
      if (Number(first) > 12) dayFirst = true;
      if (Number(second) > 12) monthFirst = true;
    } else if (WITH_POINT.test(text)) points++;
  }
  return { decimal: commas === points ? fallback : commas > points ? "," : ".", monthFirst: monthFirst && !dayFirst };
}

/**
 * Um código não é um número, mesmo só com dígitos: zeros à esquerda e números com
 * mais de 15 dígitos se perderiam. O Excel os estraga ao abrir um CSV.
 */
export const isCode = (text: string): boolean => /^\d+$/.test(text) && (/^0\d/.test(text) || text.length > 15);

/** Interpreta o texto de uma célula. O que não é claramente outra coisa continua texto. */
export function toCell(source: string, dialect: Dialect): FreeCell {
  const text = source.trim();
  if (text === "") return {};
  if (/^(verdadeiro|true)$/i.test(text)) return { value: true };
  if (/^(falso|false)$/i.test(text)) return { value: false };
  if (isCode(text)) return { value: text };
  const date = readDate(text, dialect);
  if (date !== null) return { value: date, format: { type: "date" } };
  const moment = readMoment(text, dialect);
  if (moment) return moment;

  const match = new RegExp(String.raw`^(?<minus>-)?\s*(?<symbol>${SYMBOL})?\s*(?<sign>[+-])?(?<digits>[\d.,]+)\s*(?<percent>%)?$`).exec(text);
  const { minus, symbol, sign, digits, percent } = match?.groups ?? {};
  const number = digits === undefined ? null : readNumber(digits, dialect.decimal);
  if (number === null) return { value: source };
  const value = minus || sign === "-" ? -number : number;
  const decimals = Math.min(/[.,](\d+)$/.exec(digits!)?.[1]?.length ?? 0, 10);
  if (percent) return { value: Number((value / 100).toPrecision(15)), format: { type: "percent", decimals: Number.isInteger(number) ? 0 : decimals } };
  if (symbol) return { value, format: { type: "currency", currency: symbol === "R$" ? "BRL" : symbol === "€" ? "EUR" : "USD" } };
  return { value, ...(/\d[.,]\d{3}[.,]/.test(digits!) && { format: { type: "number", decimals } }) };
}

function readNumber(digits: string, decimal: Dialect["decimal"]): number | null {
  const [group, point] = decimal === "," ? [".", ","] : [",", "."];
  const [integers = "", fraction, ...rest] = digits.split(point);
  if (rest.length > 0 || (fraction !== undefined && !/^\d+$/.test(fraction))) return null;
  const isGrouped = integers.includes(group);
  // "1.2.3" é uma versão, e "10.20" com vírgula decimal não é nada.
  if (isGrouped ? !integers.split(group).every((part, index) => (index === 0 ? /^\d{1,3}$/ : /^\d{3}$/).test(part)) : !/^\d+$/.test(integers)) return null;
  const plain = integers.replaceAll(group, "");
  if (plain.length + (fraction?.length ?? 0) > 15) return null;
  return Number(`${plain}.${fraction ?? 0}`);
}

const TIME = /^(?:(\S+)[ T])?(\d{1,4}:[0-5]\d(?::[0-5]\d(?:[.,]\d{1,6})?)?)(?:Z|\+00:00)?$/;

/** Uma hora, com ou sem data. O formato repete o que estava escrito. */
function readMoment(text: string, dialect: Dialect): FreeCell | null {
  const [, day, time] = TIME.exec(text) ?? [];
  if (time === undefined) return null;
  const date = day === undefined ? null : readDate(day, dialect);
  if (day !== undefined && date === null) return null;
  // Os sistemas gravam até milionésimos, e o Excel mostra só milésimos.
  const [clock = "", fraction = ""] = time.split(/[.,]/);
  const value = momentToSerial(`${date ? `${date}T` : ""}${clock}${fraction && `.${fraction.slice(0, 3)}`}`);
  if (value === null) return null;
  const [hours = "", , seconds] = clock.split(":");
  const code = (Number(hours) > 23 ? "[h]:mm" : hours.length === 1 ? "h:mm" : "hh:mm") + (seconds === undefined ? "" : ":ss") + (Number(fraction) > 0 ? `.${"0".repeat(Math.min(fraction.length, 3))}` : "");
  return { value, format: { type: "custom", code: date ? `dd/mm/yyyy ${code}` : code } };
}

function readDate(text: string, { monthFirst }: Dialect): string | null {
  // Alguns sistemas põem a hora zerada em toda data.
  const plain = text.replace(/[ T]00:00(:00(\.0+)?)?$/, "");
  const short = SHORT_DATE.exec(plain);
  let date = plain;
  if (short) {
    const [, first = "", second = "", year = ""] = short;
    const [day, month] = monthFirst ? [second, first] : [first, second];
    const full = year.length === 4 ? year : `${Number(year) < 30 ? "20" : "19"}${year}`;
    date = `${full}-${month.padStart(2, "0")}-${day.padStart(2, "0")}`;
  }
  return /^\d{4}-\d{2}-\d{2}$/.test(date) && dateToSerial(date) !== null ? date : null;
}
