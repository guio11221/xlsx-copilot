import { EXCEL } from "../excel/limits.ts";
import { checkFormatCode } from "../excel/format-code.ts";
import { formatFromPortuguese } from "../excel/format-edit.ts";
import { formatValue, IMPOSSIBLE_DATE } from "../excel/format-value.ts";
import { limitText, toNumber, toText } from "./convert.ts";
import { wildcardPattern } from "./criteria.ts";
import type { RangeView } from "./range-view.ts";
import { isError, type CellError, type CellValue } from "./values.ts";

/** SUBSTITUTE. Diferencia maiúsculas. Sem `occurrence`, troca todas as vezes que aparece. */
export function substitute(text: string, old: string, replacement: string, occurrence: number | null): CellValue {
  if (occurrence !== null && occurrence < 1) return { error: "#VALUE!" };
  if (old === "") return text;
  const parts = text.split(old);
  if (occurrence === null) {
    // Medido antes, para um texto enorme nem chegar a ser montado.
    const length = text.length + (parts.length - 1) * (replacement.length - old.length);
    return length > EXCEL.maxCellText ? { error: "#VALUE!" } : parts.join(replacement);
  }
  if (occurrence >= parts.length) return text;
  return limitText(parts.slice(0, occurrence).join(old) + replacement + parts.slice(occurrence).join(old));
}

/** FIND diferencia maiúsculas; SEARCH não, e aceita curingas. A posição começa em 1. */
export function findText(name: "FIND" | "SEARCH", wanted: string, text: string, start: number): CellValue {
  if (start < 1 || start > text.length + 1) return { error: "#VALUE!" };
  const rest = text.slice(start - 1);
  const found = name === "FIND" ? rest.indexOf(wanted) : rest.search(wildcardPattern(wanted, { whole: false }));
  return found < 0 ? { error: "#VALUE!" } : found + start;
}

/** PROPER: maiúscula em toda letra que não vem depois de outra letra. */
export function capitalize(text: string): string {
  return text.toLowerCase().replace(/\p{L}+/gu, (word) => {
    const [first = "", ...rest] = word;
    return first.toUpperCase() + rest.join("");
  });
}

export function repeat(text: string, times: number): CellValue {
  if (times < 0 || text.length * times > EXCEL.maxCellText) return { error: "#VALUE!" };
  return text.repeat(times);
}

let last = { code: "", format: "" };

/**
 * TEXT. O Excel lê o código no idioma de quem abre o arquivo, e não em inglês, como
 * os formatos das células. Aqui vale o português: `aaaa` e `0,00`.
 */
export function writeText(value: Exclude<CellValue, CellError>, code: string): CellValue {
  if (typeof value === "boolean") return toText(value);
  if (code === "") return "";
  // Uma coluna inteira costuma repetir o mesmo código.
  if (last.code !== code) last = { code, format: formatFromPortuguese(code, true) };
  const { format } = last;
  // Só espaços não formam um código, mas aqui são um texto como outro qualquer.
  if (code.trim() === "") return code;
  if (checkFormatCode(format) !== null) return { error: "#VALUE!" };
  const number = toNumber(value);
  const { text } = formatValue(isError(number) ? toText(value) : number, format);
  return text === IMPOSSIBLE_DATE ? { error: "#VALUE!" } : limitText(text);
}

/** TEXTJOIN e CONCAT: junta valores e intervalos, linha por linha. */
export function joinText(separator: string, ignoreEmpty: boolean, parts: (RangeView | CellValue)[]): CellValue {
  // Sem separador, um texto vazio não muda o resultado, e assim A:A não é percorrida inteira.
  const skipEmpty = ignoreEmpty || separator === "";
  const texts: string[] = [];
  let length = 0;
  for (const part of parts) {
    for (const value of isRange(part) ? valuesInOrder(part, skipEmpty) : [part]) {
      if (isError(value)) return value;
      const text = toText(value);
      if (skipEmpty && text === "") continue;
      length += text.length + (texts.length > 0 ? separator.length : 0);
      if (length > EXCEL.maxCellText) return { error: "#VALUE!" };
      texts.push(text);
    }
  }
  return texts.join(separator);
}

function isRange(part: RangeView | CellValue): part is RangeView {
  return typeof part === "object" && part !== null && "filled" in part;
}

function* valuesInOrder(range: RangeView, ignoreEmpty: boolean): Generator<CellValue> {
  if (ignoreEmpty) {
    const filled = [...range.filled()].sort((a, b) => a.row - b.row || a.col - b.col);
    for (const { value } of filled) yield value;
    return;
  }
  for (let row = 0; row < range.rows; row++) for (let col = 0; col < range.cols; col++) yield range.at(row, col);
}
