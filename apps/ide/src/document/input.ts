import { dateToSerial, fromPortuguese, toPortuguese, type ColumnType, type FreeCell, type RowValue } from "@xlsx-copilot/core";

/**
 * Converte o que o usuário digitou no valor da célula, conforme a coluna.
 *
 * O que não dá para converter é guardado como texto, em vez de descartado: a
 * validação aponta o erro e o usuário corrige sem ter que digitar de novo.
 */
export function parseInput(text: string, type: ColumnType): RowValue {
  if (type === "text") return text === "" ? null : text;
  const trimmed = text.trim();
  if (trimmed === "") return null;
  switch (type) {
    case "number":
    case "currency":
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
    case "formula":
      return null;
  }
}

/** O inverso de `parseInput`: o texto que aparece ao editar a célula. */
export function toEditText(value: RowValue, type: ColumnType): string {
  if (value === null) return "";
  if (typeof value === "boolean") return value ? "VERDADEIRO" : "FALSO";
  if (typeof value === "number") {
    return type === "percent" ? `${formatNumber(cleanDecimal(value * 100))}%` : formatNumber(value);
  }
  const date = type === "date" && /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  return date ? `${date[3]}/${date[2]}/${date[1]}` : value;
}

/**
 * Interpreta o que foi digitado em uma célula livre, como o Excel faz: "10%"
 * vira porcentagem, "R$ 5" vira moeda, "1/2/2026" vira data e "=" começa uma
 * fórmula. Um apóstrofo no início força texto.
 *
 * Ao contrário do Excel, códigos não são estragados: "00123" e números com mais
 * de 15 dígitos ficam como texto.
 */
export function parseFreeInput(text: string, current: FreeCell | undefined): FreeCell {
  const style = current?.style && { style: current.style };
  // O formato de data só vale para datas; os outros continuam ao trocar o valor.
  const kept = current?.format?.type === "date" ? undefined : current?.format;
  const cell = (content: FreeCell, format: FreeCell["format"] = kept): FreeCell => ({ ...content, ...(format && { format }), ...style });

  if (text === "") return cell({});
  if (text.startsWith("'")) return cell({ value: text.slice(1) });
  if (/^=./s.test(text)) return cell({ formula: fromPortuguese(text.slice(1).trim()) }, current?.format);

  const trimmed = text.trim();
  if (/^(verdadeiro|falso)$/i.test(trimmed)) return cell({ value: /^v/i.test(trimmed) });
  const date = /^\d{1,2}[/.-]\d{1,2}[/.-](\d{4}|\d{2})$/.test(trimmed) ? parseDate(trimmed) : null;
  if (date !== null && dateToSerial(date) !== null) return cell({ value: date }, { type: "date" });
  if (/^[+-]?0\d/.test(trimmed) || trimmed.replace(/\D/g, "").length > 15) return cell({ value: text });

  const percent = /^(.*\d)\s*%$/.exec(trimmed);
  const number = parseNumber(percent ? percent[1]! : trimmed);
  if (number === null) return cell({ value: text });
  if (percent) return cell({ value: cleanDecimal(number / 100) }, kept ?? { type: "percent", decimals: /[.,]\d/.test(trimmed) ? 2 : 0 });
  // Em uma célula já em porcentagem, 10 significa 10%.
  if (kept?.type === "percent") return cell({ value: cleanDecimal(number / 100) });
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
  const text = toEditText(value ?? null, format?.type ?? "number");
  // Sem o apóstrofo, um texto como "=a" ou "10" mudaria de tipo só por editar.
  if (typeof value !== "string" || format?.type === "date") return text;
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

function formatNumber(value: number): string {
  return String(value).replace(".", ",");
}

/** Remove o resíduo binário de contas simples: 0.07 * 100 dá 7.000000000000001. */
function cleanDecimal(value: number): number {
  return Number(value.toPrecision(15));
}
