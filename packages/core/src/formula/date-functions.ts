import { datePartsOf, partsToSerial, partsToTime } from "../excel/dates.ts";
import { parseDate, parseMoment } from "../excel/typed-text.ts";
import type { RangeView } from "./range-view.ts";
import { isError, type CellError, type CellValue } from "./values.ts";

// Datas são números: os dias contados desde 1900. Todas estas funções recebem
// e devolvem esse número, e quem mostra a célula é que o escreve como data.

const INVALID: CellError = { error: "#NUM!" };

/** Hoje, no fuso do computador. O Excel recalcula ao abrir o arquivo. */
export function today(now = new Date()): number {
  return partsToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate())!;
}

/** NOW. O Excel guarda centésimos de segundo. */
export function now(date = new Date()): number {
  const seconds = date.getSeconds() + Math.floor(date.getMilliseconds() / 10) / 100;
  return today(date) + partsToTime(date.getHours(), date.getMinutes(), seconds);
}

/** TIME. O que passa do normal avança, e dias inteiros são descartados: TIME(25,0,0) é 1 hora. */
export function createTime(hours: number, minutes: number, seconds: number): CellValue {
  if ([hours, minutes, seconds].some((part) => Math.abs(part) > 32_767)) return INVALID;
  const total = hours * 3600 + minutes * 60 + seconds;
  return total < 0 ? INVALID : partsToTime(0, 0, total % 86_400);
}

/** HOUR, MINUTE e SECOND. Arredondam para o segundo mais próximo, como o Excel. */
export function timePart(part: "hour" | "minute" | "second", serial: number): CellValue {
  if (!datePartsOf(serial)) return INVALID;
  const seconds = Math.round(serial * 86_400) % 86_400;
  if (part === "second") return seconds % 60;
  return part === "minute" ? Math.floor(seconds / 60) % 60 : Math.floor(seconds / 3600);
}

/** DATE. Mês e dia fora do normal avançam ou voltam: DATE(2026,14,1) é 1º de fevereiro de 2027. */
export function createDate(year: number, month: number, day: number): CellValue {
  // O Excel lê anos de 0 a 1899 como contados a partir de 1900.
  return partsToSerial(year >= 0 && year < 1900 ? year + 1900 : year, month, day) ?? INVALID;
}

export function datePart(part: "year" | "month" | "day", serial: number): CellValue {
  return datePartsOf(serial)?.[part] ?? INVALID;
}

/** EDATE: a mesma data meses antes ou depois. 31 de janeiro mais um mês é o último dia de fevereiro. */
export function addMonths(serial: number, months: number): CellValue {
  const parts = datePartsOf(serial);
  if (!parts) return INVALID;
  const last = datePartsOf(partsToSerial(parts.year, parts.month + months + 1, 0) ?? -1);
  return last ? createDate(last.year, last.month, Math.min(parts.day, last.day)) : INVALID;
}

/** EOMONTH: o último dia do mês, meses antes ou depois. */
export function endOfMonth(serial: number, months: number): CellValue {
  const parts = datePartsOf(serial);
  return (parts && partsToSerial(parts.year, parts.month + months + 1, 0)) ?? INVALID;
}

/** WEEKDAY. O tipo diz em que dia a semana começa: 1 é domingo, 2 é segunda. */
export function weekday(serial: number, type: number): CellValue {
  const day = Math.floor(serial);
  if (day < 0) return INVALID;
  /** Dias desde o último dia da semana informado, com 0 para domingo. */
  const since = (start: number) => (((day - 1 - start) % 7) + 7) % 7;
  if (type === 1) return since(0) + 1;
  if (type === 2) return since(1) + 1;
  if (type === 3) return since(1);
  return type >= 11 && type <= 17 ? since(type - 10) + 1 : INVALID;
}

/** WEEKNUM. A semana 1 é a que tem o dia 1º de janeiro, e o tipo diz em que dia elas começam. */
export function weekNumber(serial: number, type: number): CellValue {
  if (type === 21) return isoWeekNumber(serial);
  const year = datePartsOf(serial)?.year;
  // Aqui o tipo 3 não existe: ele só muda a numeração dos dias.
  if (year === undefined || !(type === 1 || type === 2 || (type >= 11 && type <= 17))) return INVALID;
  const first = partsToSerial(year, 1, 1)!;
  return Math.floor((Math.floor(serial) - first + (weekday(first, type) as number) - 1) / 7) + 1;
}

/** ISOWEEKNUM. A semana começa na segunda e pertence ao ano em que cai a quinta-feira dela. */
export function isoWeekNumber(serial: number): CellValue {
  const day = Math.floor(serial);
  const thursday = day - (weekday(day, 2) as number) + 4;
  const year = datePartsOf(thursday)?.year;
  return year === undefined || day < 0 ? INVALID : Math.floor((thursday - partsToSerial(year, 1, 1)!) / 7) + 1;
}

/** YEARFRAC. A base diz como contar: 0 e 4 com meses de 30 dias, 1 com os dias reais, 2 e 3 com anos de 360 e 365. */
export function yearFraction(start: number, end: number, basis: number): CellValue {
  const [low, high] = [Math.floor(Math.min(start, end)), Math.floor(Math.max(start, end))];
  const from = datePartsOf(low);
  const to = datePartsOf(high);
  if (!from || !to || basis < 0 || basis > 4) return INVALID;
  if (basis === 2) return (high - low) / 360;
  if (basis === 3) return (high - low) / 365;
  if (basis === 1) return (high - low) / averageYear(from, to, low, high);
  let [first, last] = [from.day, to.day];
  if (basis === 4) [first, last] = [Math.min(first, 30), Math.min(last, 30)];
  else {
    const endsFebruary = ({ month }: { month: number }, serial: number) => month === 2 && datePartsOf(serial + 1)?.month === 3;
    if (endsFebruary(from, low)) {
      if (endsFebruary(to, high)) last = 30;
      first = 30;
    }
    if (last === 31 && first >= 30) last = 30;
    first = Math.min(first, 30);
  }
  return ((to.year - from.year) * 360 + (to.month - from.month) * 30 + last - first) / 360;
}

type Parts = NonNullable<ReturnType<typeof datePartsOf>>;

/** Quantos dias tem o ano, em média, no período. */
function averageYear(from: Parts, to: Parts, low: number, high: number): number {
  const isLeap = (year: number) => (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
  const isUpToOneYear = to.year === from.year || (to.year === from.year + 1 && (to.month < from.month || (to.month === from.month && to.day <= from.day)));
  if (!isUpToOneYear) return (partsToSerial(to.year + 1, 1, 1)! - partsToSerial(from.year, 1, 1)!) / (to.year - from.year + 1);
  if (to.year === from.year) return isLeap(from.year) ? 366 : 365;
  const hasLeapDay = [from.year, to.year].some((year) => {
    const day = isLeap(year) ? partsToSerial(year, 2, 29)! : -1;
    return day >= low && day <= high;
  });
  return hasLeapDay ? 366 : 365;
}

/** DATEVALUE: só a data, mesmo que o texto tenha também a hora. */
export function readDateText(text: string): CellValue {
  const trimmed = text.trim();
  const serial = parseDate(trimmed.split(/\s/)[0]!) === null ? null : parseMoment(trimmed);
  return serial === null ? { error: "#VALUE!" } : Math.floor(serial);
}

/** DATEDIF: anos, meses ou dias completos entre duas datas. */
export function dateDifference(start: number, end: number, unit: string): CellValue {
  const from = datePartsOf(start);
  const to = datePartsOf(end);
  if (!from || !to || Math.floor(start) > Math.floor(end)) return INVALID;
  const months = (to.year - from.year) * 12 + to.month - from.month - (to.day < from.day ? 1 : 0);
  switch (unit.toUpperCase()) {
    case "Y":
      return Math.floor(months / 12);
    case "M":
      return months;
    case "D":
      return Math.floor(end) - Math.floor(start);
    case "YM":
      return months % 12;
    case "MD":
      return Math.floor(end) - partsToSerial(to.year, to.month - (to.day < from.day ? 1 : 0), from.day)!;
    case "YD": {
      const hadBirthday = to.month > from.month || (to.month === from.month && to.day >= from.day);
      return Math.floor(end) - partsToSerial(hadBirthday ? to.year : to.year - 1, from.month, from.day)!;
    }
    default:
      return INVALID;
  }
}

/** Datas de feriado, sem repetição e sem as que já caem no fim de semana. */
export function readHolidays(range: RangeView | null): number[] | CellError {
  const days = new Set<number>();
  for (const { value } of range?.filled() ?? []) {
    if (isError(value)) return value;
    if (typeof value !== "number") return { error: "#VALUE!" };
    if (!isWeekend(Math.floor(value))) days.add(Math.floor(value));
  }
  return [...days];
}

/** NETWORKDAYS: dias úteis entre duas datas, contando as duas. Negativo se a ordem for inversa. */
export function countWorkdays(start: number, end: number, holidays: number[]): CellValue {
  const [from, to] = [Math.floor(start), Math.floor(end)];
  if (from < 0 || to < 0) return INVALID;
  return from <= to ? workdaysBetween(from, to, holidays) : -workdaysBetween(to, from, holidays);
}

/** WORKDAY: a data depois de tantos dias úteis. */
export function addWorkdays(start: number, days: number, holidays: number[]): CellValue {
  const from = Math.floor(start);
  if (!datePartsOf(from)) return INVALID;
  if (days === 0) return from;
  // Avançar dia a dia seria lento com números grandes. Como a contagem só
  // cresce com a distância, dá para achar a data dividindo o caminho ao meio.
  const forward = days > 0;
  const reached = (distance: number) =>
    (forward ? workdaysBetween(from + 1, from + distance, holidays) : workdaysBetween(from - distance, from - 1, holidays)) >= Math.abs(days);
  let low = 1;
  let high = forward ? MAX_SERIAL - from : from;
  if (high < 1 || !reached(high)) return INVALID;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (reached(middle)) high = middle;
    else low = middle + 1;
  }
  return forward ? from + low : from - low;
}

/** 31/12/9999. */
const MAX_SERIAL = 2_958_465;

/** O resto da divisão por 7 é 0 no sábado e 1 no domingo. */
function isWeekend(serial: number): boolean {
  return serial % 7 < 2;
}

function workdaysBetween(from: number, to: number, holidays: number[]): number {
  const weeks = Math.floor((to - from + 1) / 7);
  let count = weeks * 5;
  for (let day = from + weeks * 7; day <= to; day++) if (!isWeekend(day)) count++;
  for (const holiday of holidays) if (holiday >= from && holiday <= to) count--;
  return count;
}
