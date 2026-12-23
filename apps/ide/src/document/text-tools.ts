import type { CellValue } from "@xlsx-copilot/core";
import { parseFreeInput } from "./input.ts";

export type TextChange = "upper" | "lower" | "title" | "trim";

/** Partículas que ficam em minúsculas no meio de um nome: "Maria da Silva". */
const PARTICLES = new Set(["a", "as", "com", "da", "das", "de", "do", "dos", "e", "em", "na", "nas", "no", "nos", "o", "os", "ou", "para", "por"]);

export function changeText(text: string, change: TextChange): string {
  switch (change) {
    case "upper":
      return text.toLocaleUpperCase("pt-BR");
    case "lower":
      return text.toLocaleLowerCase("pt-BR");
    case "trim":
      // O espaço que não quebra vem de páginas da internet e não sai com o comum.
      return text.replace(/[ \u00a0]+/g, " ").replace(/^ | $/gm, "");
    case "title":
      return text.toLocaleLowerCase("pt-BR").replace(/[\p{L}\p{N}]+(?:['’][\p{L}]+)?/gu, (word, at: number) => (at > 0 && PARTICLES.has(word) ? word : word[0]!.toLocaleUpperCase("pt-BR") + word.slice(1)));
  }
}

/** O texto que, digitado, vira o número, a data ou a hora que está escrito em uma célula de texto. `null` se não for um. */
export function numberText(value: CellValue): string | null {
  if (typeof value !== "string") return null;
  // Aqui quem pede sabe que é um número: os zeros à esquerda não são mais um código.
  const text = value.replace(/[\s\u00a0]+/g, " ").trim().replace(/^([+-]?)0+(?=\d+([.,]\d+)?$)/, "$1");
  const { value: read, format } = parseFreeInput(text, undefined);
  return typeof read === "number" || format?.type === "date" ? text : null;
}

/** Divide cada texto pelo separador, deixando todas as linhas com o mesmo número de colunas. */
export function splitTexts(texts: readonly string[], separator: string): string[][] {
  // Vários espaços seguidos são um só: são usados para alinhar.
  const rows = texts.map((text) => (separator === "" ? [text] : separator === " " ? text.trim().split(/[ \u00a0]+/) : splitQuoted(text, separator)));
  const width = Math.max(1, ...rows.map((row) => row.length));
  return rows.map((row) => [...row, ...Array.from({ length: width - row.length }, () => "")]);
}

/** O separador dentro de aspas faz parte do texto, como em um CSV. */
function splitQuoted(text: string, separator: string): string[] {
  if (!text.includes('"')) return text.split(separator).map((part) => part.trim());
  const parts: string[] = [];
  let part = "";
  let quoted = false;
  for (let index = 0; index < text.length; index++) {
    if (text[index] === '"') {
      if (quoted && text[index + 1] === '"') part += text[++index];
      else quoted = !quoted;
    } else if (!quoted && text.startsWith(separator, index)) {
      parts.push(part.trim());
      part = "";
      index += separator.length - 1;
    } else part += text[index];
  }
  return [...parts, part.trim()];
}

/** O separador que mais parece ser o destes textos. */
export function guessSeparator(texts: readonly string[]): string {
  const filled = texts.filter((text) => text.trim() !== "").slice(0, 200);
  return ["\t", ";", "|", ",", " "].find((separator) => filled.length > 0 && filled.filter((text) => text.includes(separator)).length >= filled.length / 2) ?? ";";
}
