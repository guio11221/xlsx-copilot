import { dateToSerial, fromPortuguese, isPercent, momentParts, momentToSerial, serialToMoment, toPortuguese, type FreeCell, type NumericFormat, type RowValue } from "@xlsx-copilot/core";

/** O que decide como ler e escrever um valor: uma coluna de tabela ou o formato de uma célula. */
type Kind = NumericFormat | { type: "text" | "boolean" | "formula" };

/** Sem formato, uma célula é lida como número. */
export const PLAIN: NumericFormat = { type: "number" };

const isFormat = (kind: Kind): kind is NumericFormat => !["text", "boolean", "formula"].includes(kind.type);
const formatOf = (kind: Kind): NumericFormat | undefined => (isFormat(kind) ? kind : undefined);

/**
 * Converte o que o usuário digitou no valor da célula, conforme a coluna.
 *
 * O que não dá para converter é guardado como texto, em vez de descartado: a
 * validação aponta o erro e o usuário corrige sem ter que digitar de novo.
 */
export function parseInput(text: string, kind: Kind): RowValue {
  if (kind.type === "text") return text === "" ? null : text;
  const trimmed = text.trim();
  if (trimmed === "") return null;
  const format = formatOf(kind);
  if (format?.type === "custom" && momentParts(format)) return parseMoment(trimmed) ?? parseNumber(trimmed) ?? text;
  switch (isPercent(format) ? "percent" : kind.type) {
    case "number":
    case "currency":
    case "custom":
      return parseNumber(trimmed) ?? text;
    case "percent": {
      // Como no Excel, digitar 10 em uma coluna de porcentagem significa 10%.
      const number = parseNumber(trimmed.replace(/\s*%$/, ""));
      return number === null ? text : cleanDecimal(number / 100);
    }
    case "date":
      return parseDate(trimmed) ?? text;
    case "boolean":
      if (/^(verdadeiro|sim|true|v|s)$/i.test(trimmed)) return true;
      if (/^(falso|não|nao|false|f|n)$/i.test(trimmed)) return false;
      return text;
    default:
      return null;
  }
}

/** O inverso de `parseInput`: o texto que aparece ao editar a célula. */
export function toEditText(source: RowValue, kind: Kind): string {
  const format = formatOf(kind);
  const parts = format?.type === "custom" ? momentParts(format) : null;
  const value = typeof source === "string" && parts ? (momentToSerial(source) ?? source) : source;
  if (value === null) return "";
  if (typeof value === "boolean") return value ? "VERDADEIRO" : "FALSO";
  if (typeof value === "number") {
    if (parts) return formatMoment(value, parts.date) ?? formatNumber(value);
    return isPercent(format) ? `${formatNumber(cleanDecimal(value * 100))}%` : formatNumber(value);
  }
  const date = kind.type === "date" && /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  return date ? `${date[3]}/${date[2]}/${date[1]}` : value;
}

/**
 * Interpreta o que foi digitado em uma célula livre, como o Excel faz: "10%"
 * vira porcentagem, "R$ 5" vira moeda, "1/2/2026" vira data, "14:30" vira hora e
 * "=" começa uma fórmula. Um apóstrofo no início força texto.
 *
 * Ao contrário do Excel, códigos não são estragados: "00123" e números com mais
 * de 15 dígitos ficam como texto.
 */
export function parseFreeInput(text: string, current: FreeCell | undefined): FreeCell {
  const style = current?.style && { style: current.style };
  // Os formatos de data e de hora só valem para elas; os outros continuam ao trocar o valor.
  const shown = momentParts(current?.format);
  const kept = shown ? undefined : current?.format;
  const cell = (content: FreeCell, format: FreeCell["format"] = kept): FreeCell => ({ ...content, ...(format && { format }), ...style });

  if (text === "") return cell({});
  if (text.startsWith("'")) return cell({ value: text.slice(1) });
  if (/^=./s.test(text)) return cell({ formula: fromPortuguese(text.slice(1).trim()) }, current?.format);

  const trimmed = text.trim();
  if (/^(verdadeiro|falso)$/i.test(trimmed)) return cell({ value: /^v/i.test(trimmed) });
  const date = /^\d{1,2}[/.-]\d{1,2}[/.-](\d{4}|\d{2})$/.test(trimmed) ? parseDate(trimmed) : null;
  const custom = current?.format?.type === "custom" ? current.format : undefined;
  if (date !== null && dateToSerial(date) !== null) {
    return shown?.date && custom ? cell({ value: dateToSerial(date)! }, custom) : cell({ value: date }, { type: "date" });
  }
  const moment = trimmed.includes(":") ? parseMoment(trimmed) : null;
  if (moment !== null) return cell({ value: moment }, shown?.time && custom ? custom : { type: "custom", code: momentCode(trimmed, moment) });
  if (/^[+-]?0\d/.test(trimmed) || trimmed.replace(/\D/g, "").length > 15) return cell({ value: text });

  const percent = /^(.*\d)\s*%$/.exec(trimmed);
  const number = parseNumber(percent ? percent[1]! : trimmed);
  if (number === null) return cell({ value: text });
  if (percent) return cell({ value: cleanDecimal(number / 100) }, kept ?? { type: "percent", decimals: /[.,]\d/.test(trimmed) ? 2 : 0 });
  // Em uma célula já em porcentagem, 10 significa 10%.
  if (isPercent(kept)) return cell({ value: cleanDecimal(number / 100) });
  const currency = /^[+-]?\s*(R\$|US\$|\$|€)|€$/.exec(trimmed);
  if (currency) {
    const symbol = currency[1] ?? "€";
    return cell({ value: number }, kept ?? { type: "currency", currency: symbol === "R$" ? "BRL" : symbol === "€" ? "EUR" : "USD" });
  }
  return cell({ value: number });
}

/** Texto para editar uma célula livre. É o inverso de `parseFreeInput`. */
export function toFreeEditText({ value, formula, format }: FreeCell): string {
  if (formula !== undefined) return `=${toPortuguese(formula)}`;
  const text = toEditText(value ?? null, format ?? PLAIN);
  // Sem o apóstrofo, um texto como "=a" ou "10" mudaria de tipo só por editar.
  if (typeof value !== "string" || format?.type === "date" || (momentParts(format) && momentToSerial(value) !== null)) return text;
  const read = parseFreeInput(text, format && { format });
  return read.value === value ? text : `'${text}`;
}

function parseNumber(text: string): number | null {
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

function parseDate(text: string): string | null {
  // Só muda a ordem. Se o dia existe ou não, quem confere é o core.
  const match = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})$/.exec(text);
  if (!match) return /^\d{4}-\d{2}-\d{2}$/.test(text) ? text : null;
  const [, day = "", month = "", year = ""] = match;
  // Com dois dígitos, o Excel usa 2000 a 2029 e 1930 a 1999.
  const full = year.length === 4 ? year : `${Number(year) < 30 ? "20" : "19"}${year}`;
  return `${full}-${month.padStart(2, "0")}-${day.padStart(2, "0")}`;
}

/** Lê uma hora, com ou sem data antes: `14:30`, `2:30 PM`, `23/12/2026 14:30`. Devolve em dias. */
function parseMoment(text: string): number | null {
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

/** O formato que mostra uma hora do jeito que ela foi digitada. */
function momentCode(text: string, value: number): string {
  const [, , seconds, fraction] = /:(\d+)(?::(\d+)([.,]\d+)?)?/.exec(text) ?? [];
  const tail = `:mm${seconds === undefined ? "" : ":ss"}${fraction ? `.${"0".repeat(fraction.length - 1)}` : ""}`;
  if (/[/-]|\.\d+\s/.test(text)) return `dd/mm/yyyy hh${tail}`;
  if (/m$/i.test(text)) return `h${tail} AM/PM`;
  return (value >= 1 ? "[h]" : "hh") + tail;
}

/** Uma hora para editar. Sem data no formato, um total de horas passa de 24. */
function formatMoment(value: number, showsDate: boolean): string | null {
  const moment = serialToMoment(value);
  if (!moment) return null;
  const { date, time } = moment;
  const clock = time.replace(".", ",");
  // Acima de 9999 horas, só pode ser uma data com o formato de hora.
  if (date === null || (!showsDate && value * 24 < 10_000)) {
    return clock.replace(/^\d+/, (hours) => String(Number(hours) + Math.floor(value + 1e-9) * 24).padStart(2, "0"));
  }
  const [year, month, day] = date.split("-");
  return `${day}/${month}/${year}${clock === "00:00" ? "" : ` ${clock}`}`;
}

function formatNumber(value: number): string {
  return String(value).replace(".", ",");
}

/** Remove o resíduo binário de contas simples: 0.07 * 100 dá 7.000000000000001. */
function cleanDecimal(value: number): number {
  return Number(value.toPrecision(15));
}
