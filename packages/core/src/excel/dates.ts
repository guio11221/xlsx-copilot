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

  const serial = timeToSerial(time);
  return serial >= 1 ? serial : null;
}

function timeToSerial(time: number): number {
  const days = (time - EPOCH) / DAY_MS;
  // O Excel acha que 29/02/1900 existiu (herança do Lotus 1-2-3), então
  // as datas anteriores a março de 1900 ficam um número atrás.
  return days < 61 ? days - 1 : days;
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
  const serial = timeToSerial(Date.UTC(year, month - 1, day));
  return serial >= 0 && serial <= 2_958_465 ? serial : null;
}
