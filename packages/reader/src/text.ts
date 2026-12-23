import { readXml } from "./xml.ts";

/** Lê a lista de textos, que as células citam pela posição. */
export function readSharedStrings(source: string | null): { texts: string[]; formatted: Set<number> } {
  const texts: string[] = [];
  /** Textos em que só uma parte tem negrito ou cor. */
  const formatted = new Set<number>();
  if (!source) return { texts, formatted };
  let current: string | null = null;
  // Em japonês, a pronúncia vem junto e não faz parte do texto.
  let inPhonetic = false;
  readXml(source, {
    open(name) {
      if (name === "si") texts.push("");
      if (name === "rPh") inPhonetic = true;
      if (name === "rPr") formatted.add(texts.length - 1);
      if (name === "t" && !inPhonetic) current = "";
    },
    text(content) {
      if (current !== null) current += content;
    },
    close(name) {
      if (name === "rPh") inPhonetic = false;
      if (name !== "t" || current === null) return;
      texts[texts.length - 1] += decodeText(current);
      current = null;
    },
  });
  return { texts, formatted };
}

/** Desfaz a escrita `_x000D_`, que o Excel usa no XML para caracteres especiais. */
export function decodeText(text: string): string {
  return cleanText(text.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(parseInt(hex, 16))));
}

/** Tira os caracteres de controle, que o nosso formato não aceita. */
export function cleanText(text: string): string {
  return text
    .replace(/\r\n?/g, "\n")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|\p{Surrogate}/gu, "");
}
