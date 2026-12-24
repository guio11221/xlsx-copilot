import { momentToSerial } from "./dates.ts";

// Leitura do que uma pessoa escreve em português. Vale para o que é digitado em
// uma célula e para as funções que convertem textos, como VALUE.

/** Lê `1.234,50`, `R$ 5` ou `1.5`. `null` se não for um número. */
export function parseNumber(text: string): number | null {
  const plain = text.replace(/R\$|US\$|[$€\s]/g, "");
  let normalized: string;
  // "1.234" é mil duzentos e trinta e quatro, como no Brasil. Já "1.5" não
  // forma um grupo de três dígitos, então o ponto só pode ser decimal.
  if (/^[+-]?\d{1,3}(\.\d{3})+(,\d+)?$/.test(plain)) normalized = plain.replaceAll(".", "").replace(",", ".");
  else if (/^[+-]?(\d+([.,]\d*)?|[.,]\d+)(e[+-]?\d+)?$/i.test(plain)) normalized = plain.replace(",", ".");
  else return null;
  const number = Number(normalized);
  return Number.isFinite(number) ? number : null;
}

/** Passa `23/12/2026` para `2026-12-23`. `null` se não parecer uma data. */
export function parseDate(text: string): string | null {
  // Só muda a ordem. Se o dia existe ou não, quem confere é o core.
  const match = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})$/.exec(text);
  if (!match) return /^\d{4}-\d{2}-\d{2}$/.test(text) ? text : null;
  const [, day = "", month = "", year = ""] = match;
  // Com dois dígitos, o Excel usa 2000 a 2029 e 1930 a 1999.
  const full = year.length === 4 ? year : `${Number(year) < 30 ? "20" : "19"}${year}`;
  return `${full}-${month.padStart(2, "0")}-${day.padStart(2, "0")}`;
}

/** Lê uma hora, com ou sem data antes: `14:30`, `2:30 PM`, `23/12/2026 14:30`. Devolve em dias. */
export function parseMoment(text: string): number | null {
  const match = /^(?:([\d/.-]+)(?:\s+|$))?(?:(\d{1,4}):(\d{1,2})(?::(\d{1,2})(?:[.,](\d{1,3}))?)?\s*([ap]m)?)?$/i.exec(text);
  if (!match || text === "") return null;
  const [, day, hours, minutes = "0", seconds = "0", fraction = "0", half] = match;
  const date = day === undefined ? "" : parseDate(day);
  if (date === null) return null;
  if (hours === undefined) return momentToSerial(date);
  if (half && (Number(hours) < 1 || Number(hours) > 12)) return null;
  const hour = half ? (Number(hours) % 12) + (/^p/i.test(half) ? 12 : 0) : Number(hours);
  const pad = (part: string) => part.padStart(2, "0");
  return momentToSerial(`${date && `${date}T`}${hour}:${pad(minutes)}:${pad(seconds)}.${fraction}`);
}
