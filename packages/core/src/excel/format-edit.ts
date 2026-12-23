import { checkFormatCode, parseFormatCode, type FormatSection, type FormatToken } from "./format-code.ts";

const MAX_DECIMALS = 30;

/** Põe ou tira uma casa decimal de um código. `null` se não houver o que mudar, como em uma data. */
export function changeDecimals(code: string, change: 1 | -1): string | null {
  let changed = code;
  // Do fim para o começo, para uma mudança não deslocar as anteriores.
  for (const section of [...(parseFormatCode(code)?.numbers ?? [])].reverse()) {
    if (section.type !== "number" && section.type !== "scientific") continue;
    const exponent = section.tokens.findIndex(({ kind }) => kind === "exponent");
    const tokens = exponent < 0 ? section.tokens : section.tokens.slice(0, exponent);
    const point = tokens.findIndex(({ kind }) => kind === "point");
    const decimals = point < 0 ? [] : tokens.slice(point).filter(({ kind }) => kind === "digit");
    const last = decimals.at(-1) ?? tokens[point] ?? tokens.findLast(({ kind }) => kind === "digit");
    if (!last) continue;
    if (change === 1 && decimals.length < MAX_DECIMALS) changed = splice(changed, last.end, last.end, point < 0 ? ".0" : "0");
    // Em `.0`, tirar a única casa não deixaria onde escrever o número.
    const isOnlyDigit = decimals.length === 1 && !tokens.slice(0, point).some(({ kind }) => kind === "digit");
    if (change === -1 && point >= 0 && !isOnlyDigit) {
      changed = splice(changed, last.start, last.end, "");
      // Sem casas, o separador decimal ficaria sobrando.
      if (decimals.length === 1) changed = splice(changed, tokens[point]!.start, tokens[point]!.end, "");
    }
  }
  return changed === code || changed.length > 255 ? null : changed;
}

const splice = (text: string, start: number, end: number, inserted: string): string => text.slice(0, start) + inserted + text.slice(end);

const COLOR_NAMES: [english: string, portuguese: string][] = [
  ["Black", "Preto"], ["White", "Branco"], ["Red", "Vermelho"], ["Green", "Verde"], ["Blue", "Azul"], ["Yellow", "Amarelo"], ["Cyan", "Ciano"], ["Color", "Cor "],
];

/**
 * O arquivo guarda o código em inglês, `yyyy` e `0.00`, mas o Excel em português
 * mostra `aaaa` e `0,00`. É a mesma tradução que as fórmulas têm em `locale.ts`.
 *
 * @example formatToPortuguese("#,##0.00") // "#.##0,00"
 */
export function formatToPortuguese(code: string): string {
  const format = parseFormatCode(code);
  if (!format) return code;
  const sections: FormatSection[] = [...format.numbers, ...(format.text ? [format.text] : [])];
  let result = "";
  let end = 0;
  for (const token of sections.flatMap(({ tokens }) => tokens)) {
    // Os pedaços de uma data do sistema dividem o mesmo lugar do código.
    if (token.start < end) continue;
    result += code.slice(end, token.start) + translate(token, code.slice(token.start, token.end));
    end = token.end;
  }
  return result + code.slice(end);
}

function translate(token: FormatToken, source: string): string {
  switch (token.kind) {
    case "point":
      return ",";
    case "comma":
      return ".";
    case "general":
      return "Geral";
    case "date":
      if (token.unit === "fraction") return source.replace(".", ",");
      return token.unit === "year" ? "a".repeat(token.length) : source;
    case "mark":
      return translateBracket(source, 0);
    default:
      return source;
  }
}

/** Cores e condições. @param from o idioma do texto: 0 é inglês e 1 é português */
function translateBracket(source: string, from: 0 | 1): string {
  if (/^\[[<>=]/.test(source)) return from === 0 ? source.replace(".", ",") : source.replace(",", ".");
  const [, name = "", number = ""] = /^\[([a-z]+)\s*(\d*)\]$/i.exec(source) ?? [];
  const names = COLOR_NAMES.find((pair) => pair[from].trim().toLowerCase() === name.toLowerCase());
  return names ? `[${names[1 - from]}${number}]` : source;
}

const PARTS = /"[^"]*"?|\\.?|[_*].?|\[[^\]]*\]?|r\$|ge(?:ne)?ral|am\/pm|a\/p|e[+-]|a+(?!m\/pm|\/p)|;|[.,]|[^"\\_*[;]/gis;

/**
 * O inverso de `formatToPortuguese`.
 *
 * @param isStrict segue o Excel em português à risca, que mostra `yyyy` como texto. Sem
 *   isso, a letra é aceita como ano, para quem tem o costume de escrever em inglês.
 */
export function formatFromPortuguese(code: string, isStrict = false): string {
  const sections: string[][] = [[]];
  for (const [part] of code.matchAll(PARTS)) {
    if (part === ";") sections.push([]);
    else sections.at(-1)!.push(part);
  }
  return sections
    .map((parts) => {
      const isDate = parts.some((part) => /^(a+|a\/p|am\/pm|[ymdhs]|\[[hms]+\])$/i.test(part));
      return parts
        .map((part, index) => {
          if (/^a+$/i.test(part)) return "y".repeat(part.length);
          // O Excel aceita sem aspas as letras que não têm função em nenhum código, como em `R$ 0,00`.
          if (/^r\$$/i.test(part) || (isStrict && /^[cfi-lo-rt-z]$/i.test(part))) return `"${part}"`;
          if (/^ge(?:ne)?ral$/i.test(part)) return "General";
          if (part.startsWith("[")) return translateBracket(part, 1);
          // Em uma data, os sinais são só texto, a não ser nas frações de segundo.
          if (isDate) return part === "," && parts[index + 1] === "0" ? "." : part;
          return part === "," ? "." : part === "." ? "," : part;
        })
        .join("");
    })
    .join(";");
}

/** Confere um código escrito em português e o traduz. A mensagem cita o código como foi escrito. */
export function readPortugueseFormat(text: string): { code: string } | { error: string } {
  const code = formatFromPortuguese(text.trim());
  if (code.length > 255) return { error: "O código passa de 255 caracteres." };
  const error = checkFormatCode(code);
  return error === null ? { code } : { error: error.replace("0.00 ou", "0,00 ou").replace("0.00E", "0,00E").replace("ss.000", "ss,000").replace("General", "Geral") };
}
