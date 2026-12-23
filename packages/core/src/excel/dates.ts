const DAY_MS = 86_400_000;
const EPOCH = Date.UTC(1899, 11, 30);

/** Converte o número de série em `AAAA-MM-DD`, ou `null` se não for uma data possível. */
export function serialToDate(serial: number): string | null {
  const day = Math.floor(serial);
  // 60 é o 29/02/1900 que nunca existiu, e 2958465 é 31/12/9999.
  if (day < 1 || day === 60 || day > 2_958_465) return null;
  return new Date(EPOCH + (day < 60 ? day + 1 : day) * DAY_MS).toISOString().slice(0, 10);
}

/**
 * Converte `AAAA-MM-DD` no número de série que o Excel usa para datas.
 * Devolve `null` se a data não existir ou for anterior a 1900.
 *
 * Usa sempre UTC: com o fuso local, a data poderia mudar de dia.
 *
 * @example dateToSerial("2025-01-01") // 45658
 */
export function dateToSerial(date: string): number | null {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(date);
  if (!match) return null;
  const time = Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  // O Date aceita 31 de fevereiro e avança para março. Refazer o texto revela isso.
  if (new Date(time).toISOString().slice(0, 10) !== date) return null;

  const serial = daysToSerial(time);
  return serial >= 1 ? serial : null;
}

function daysToSerial(time: number): number {
  const days = (time - EPOCH) / DAY_MS;
  // O Excel acha que 29/02/1900 existiu (herança do Lotus 1-2-3), então
  // as datas anteriores a março de 1900 ficam um número atrás.
  return days < 61 ? days - 1 : days;
}

/**
 * Lê uma hora, uma data ou as duas juntas, como número de dias. Sem data, a hora
 * pode passar de 24, como na soma de um mês. `null` se o texto não for nada disso.
 *
 * @example momentToSerial("14:30") // 0.604166…
 */
export function momentToSerial(text: string): number | null {
  const match = /^(?:(\d{4}-\d{2}-\d{2})(?:[T ](?=\d)|$))?(?:(\d{1,4}):([0-5]\d)(?::([0-5]\d)(?:\.(\d{1,3}))?)?)?$/.exec(text);
  if (!match || text === "") return null;
  const [, date, hours, minutes, seconds = "0", fraction = "0"] = match;
  const day = date === undefined ? 0 : dateToSerial(date);
  if (day === null || (date !== undefined && Number(hours ?? 0) > 23)) return null;
  return day + partsToTime(Number(hours ?? 0), Number(minutes ?? 0), Number(seconds) + Number(`0.${fraction}`));
}

/** Uma hora como fração do dia. Uma divisão só, para 12:00 dar 0,5 exato. */
export const partsToTime = (hours: number, minutes: number, seconds: number): number => (hours * 3600 + minutes * 60 + seconds) / 86_400;

/**
 * O inverso de `momentToSerial`, com precisão de milésimos. A data só aparece se
 * o número passar de um dia. `null` se não for um momento possível.
 */
export function serialToMoment(serial: number): { date: string | null; time: string } | null {
  const total = Math.round(serial * DAY_MS);
  if (total < 0) return null;
  const day = Math.floor(total / DAY_MS);
  const date = day === 0 ? null : serialToDate(day);
  if (day > 0 && date === null) return null;
  const time = new Date(total % DAY_MS).toISOString().slice(11, 23);
  return { date, time: time.replace(/(:00)?\.000$/, "") };
}

export interface DateParts {
  year: number;
  month: number;
  day: number;
}

/** Ano, mês e dia de um número de série, ou `null` se não for uma data possível. */
export function datePartsOf(serial: number): DateParts | null {
  const whole = Math.floor(serial);
  // Os dois dias que só existem no Excel: 0/1/1900 e 29/2/1900.
  if (whole === 0) return { year: 1900, month: 1, day: 0 };
  if (whole === 60) return { year: 1900, month: 2, day: 29 };
  const date = serialToDate(whole);
  if (date === null) return null;
  const [year, month, day] = date.split("-").map(Number) as [number, number, number];
  return { year, month, day };
}

/** O inverso de `datePartsOf`. Mês e dia podem passar do normal: o mês 14 é fevereiro do ano seguinte. */
export function partsToSerial(year: number, month: number, day: number): number | null {
  // Abaixo de 100, o Date entenderia o ano como 19xx.
  if (year < 100) return null;
  const serial = daysToSerial(Date.UTC(year, month - 1, day));
  return serial >= 0 && serial <= 2_958_465 ? serial : null;
}
