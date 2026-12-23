import type { NumericFormat } from "@xlsx-copilot/spec";
import { INDEXED_COLORS } from "./colors.ts";

/** Um pedaço do código, com o lugar dele no texto. */
export type FormatToken = { start: number; end: number } & (
  | { kind: "literal"; text: string }
  /** `*x`: repete o caractere até encher a célula. */
  | { kind: "fill"; char: string }
  | { kind: "digit"; char: "0" | "#" | "?" }
  | { kind: "point" | "comma" | "percent" | "slash" | "text" | "general" }
  /** `E+00`: o sinal de mais só aparece se estiver no código. */
  | { kind: "exponent"; showsPlus: boolean }
  /** `elapsed` é a contagem corrida, como `[h]`, que passa de 24. */
  | { kind: "date"; unit: DateUnit; length: number; elapsed?: true }
  /** Antes ou depois do meio-dia. */
  | { kind: "half"; names: [string, string] }
  /** Só marcam a parte inteira: cor, condição e idioma. */
  | { kind: "mark" }
);

export type DateUnit = "year" | "month" | "day" | "hour" | "minute" | "second" | "fraction";

/** Como distribuir os algarismos de um número entre os lugares marcados. */
export interface DigitLayout {
  grouped: boolean;
  /** Casas que a vírgula anda antes de escrever: 2 por `%`, -3 por vírgula no fim. */
  shift: number;
}

export interface FormatSection {
  type: "general" | "number" | "scientific" | "fraction" | "date" | "text" | "literal";
  tokens: readonly FormatToken[];
  layout: DigitLayout;
  color?: string;
  condition?: { operator: string; value: number };
  /** O código pede os nomes dos meses em inglês, com `[$-409]`. */
  isEnglish?: true;
}

export interface FormatCode {
  /** Uma a três partes para números, na ordem do código. */
  numbers: readonly FormatSection[];
  /** A parte que vale para textos. */
  text?: FormatSection;
}

const COLORS: Record<string, string> = {
  black: "#000000", white: "#FFFFFF", red: "#FF0000", green: "#00FF00", blue: "#0000FF", yellow: "#FFFF00", magenta: "#FF00FF", cyan: "#00FFFF",
};

const PARTS = /"(?<quoted>[^"]*)"|\\(?<escaped>.)|_(?<space>.)|\*(?<fill>.)|\[(?<bracket>[^\]]*)\]|(?<general>general)|(?<half>am\/pm|a\/p)|(?<exponent>e[+-])|(?<date>y+|m+|d+|h+|s+|e+)|(?<digit>[0#?])|(?<other>[^"\\_*[\]])/isuy;
const SIMPLE: Record<string, "point" | "comma" | "percent" | "slash" | "text"> = { ".": "point", ",": "comma", "%": "percent", "/": "slash", "@": "text" };
const UNITS: Record<string, DateUnit> = { y: "year", e: "year", m: "month", d: "day", h: "hour", s: "second" };

/** Datas que seguem as configurações do computador. Aqui, valem as do Brasil. */
const SYSTEM_DATE = 'dddd, d "de" mmmm "de" yyyy';
const SYSTEM_TIME = "hh:mm:ss";

/** Sozinho, `@` mostra os números como no formato Geral. O pedaço não existe no código. */
export const GENERAL: FormatSection = { type: "general", tokens: [{ kind: "general", start: -1, end: -1 }], layout: { grouped: false, shift: 0 } };

class FormatCodeError extends Error {}

const cache = new Map<string, FormatCode | string>();

/** Diz o que há de errado em um código de formato, ou `null` se ele serve. */
export function checkFormatCode(code: string): string | null {
  const parsed = read(code);
  return typeof parsed === "string" ? parsed : null;
}

/** Interpreta um código de formato do Excel, como `#,##0.00;[Red]-0`. `null` se ele tiver erro. */
export function parseFormatCode(code: string): FormatCode | null {
  const parsed = read(code);
  return typeof parsed === "string" ? null : parsed;
}

function read(code: string): FormatCode | string {
  // As células de uma planilha usam sempre os mesmos poucos códigos.
  let parsed = cache.get(code);
  if (parsed === undefined) {
    try {
      parsed = parse(code);
    } catch (error) {
      if (!(error instanceof FormatCodeError)) throw error;
      parsed = error.message;
    }
    if (cache.size > 5_000) cache.clear();
    cache.set(code, parsed);
  }
  return parsed;
}

function parse(code: string): FormatCode {
  if (code.trim() === "") throw new FormatCodeError("Escreva o código do formato, como 0.00 ou hh:mm.");
  const sections = tokenize(code).map(createSection);
  if (sections.length > 4) throw new FormatCodeError("Um formato tem no máximo quatro partes separadas por ponto e vírgula.");
  const last = sections.at(-1)!;
  // A quarta parte é a dos textos. Com menos, a última também é, se tiver `@`.
  if (sections.length === 4 || last.type === "text") {
    if (sections.slice(0, -1).some(({ type }) => type === "text")) throw new FormatCodeError("O @, que representa o texto, só pode ficar na última parte.");
    if (last.type !== "text" && last.type !== "literal" && last.type !== "general") throw new FormatCodeError("A quarta parte vale para textos: use @ no lugar do texto.");
    return { numbers: sections.length === 1 ? [GENERAL] : sections.slice(0, -1), text: last };
  }
  if (sections.some(({ type }) => type === "text")) throw new FormatCodeError("O @, que representa o texto, só pode ficar na última parte.");
  return { numbers: sections };
}

type Mark = { start: number; end: number; kind: "mark"; color?: string; condition?: { operator: string; value: number }; isEnglish?: true; system?: string };

/** Separa o código em partes, e cada parte em pedaços. */
function tokenize(code: string): (FormatToken | Mark)[][] {
  const sections: (FormatToken | Mark)[][] = [[]];
  PARTS.lastIndex = 0;
  while (PARTS.lastIndex < code.length) {
    const start = PARTS.lastIndex;
    const match = PARTS.exec(code);
    if (!match) {
      const wrong = code[start]!;
      throw new FormatCodeError(wrong === '"' ? "Faltou fechar as aspas." : wrong === "[" ? "Faltou fechar o colchete." : `Falta um caractere depois de ${wrong}, ou ele está fora do lugar.`);
    }
    const at = { start, end: PARTS.lastIndex };
    const { quoted, escaped, space, fill, bracket, general, half, exponent, date, digit, other = "" } = match.groups!;
    const tokens = sections.at(-1)!;
    if (quoted !== undefined || escaped !== undefined) tokens.push({ ...at, kind: "literal", text: quoted ?? escaped! });
    // `_x` deixa um vão da largura de x, para alinhar os números entre si.
    else if (space !== undefined) tokens.push({ ...at, kind: "literal", text: " " });
    else if (fill !== undefined) tokens.push({ ...at, kind: "fill", char: fill });
    else if (bracket !== undefined) tokens.push({ ...at, ...readBracket(bracket) });
    else if (general) tokens.push({ ...at, kind: "general" });
    else if (half) tokens.push({ ...at, kind: "half", names: half.length === 3 ? [half[0]!, half[2]!] : ["AM", "PM"] });
    else if (exponent) tokens.push({ ...at, kind: "exponent", showsPlus: exponent[1] === "+" });
    else if (date) tokens.push({ ...at, kind: "date", unit: UNITS[date[0]!.toLowerCase()]!, length: /^e/i.test(date) ? 4 : date.length });
    else if (digit) tokens.push({ ...at, kind: "digit", char: digit as "0" });
    else if (other === ";") sections.push([]);
    else if (SIMPLE[other]) tokens.push({ ...at, kind: SIMPLE[other] });
    // O Excel dá como danificado um arquivo com uma letra solta no formato.
    else if (/[a-z]/i.test(other)) throw new FormatCodeError(`Escreva os textos entre aspas: "${/^[a-z]+/i.exec(code.slice(start))![0]}".`);
    else tokens.push({ ...at, kind: "literal", text: other });
  }
  return sections;
}

type Unplaced<T> = T extends unknown ? Omit<T, "start" | "end"> : never;

function readBracket(text: string): Unplaced<FormatToken | Mark> {
  if (/^(h+|m+|s+)$/i.test(text)) {
    const unit = ({ h: "hour", m: "minute", s: "second" } as const)[text[0]!.toLowerCase() as "h"];
    return { kind: "date", unit, length: text.length, elapsed: true };
  }
  const condition = /^(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?(?:e[+-]?\d+)?)$/i.exec(text);
  if (condition) return { kind: "mark", condition: { operator: condition[1]!, value: Number(condition[2]) } };
  const locale = /^\$([^-]*)(?:-(.*))?$/s.exec(text);
  if (locale) {
    const [, symbol = "", language = ""] = locale;
    // `[$R$-416]` é um símbolo de moeda, e `[$-416]` é só um idioma.
    if (symbol) return { kind: "literal", text: symbol };
    if (/^(F800|x-sysdate)/i.test(language)) return { kind: "mark", system: SYSTEM_DATE };
    if (/^(F400|x-systime)/i.test(language)) return { kind: "mark", system: SYSTEM_TIME };
    // Os 10 últimos bits dizem o idioma, e os outros, o país.
    const isEnglish = /^en\b/i.test(language) || (/^[0-9a-f]+$/i.test(language) && (Number.parseInt(language, 16) & 0x3ff) === 9);
    return { kind: "mark", ...(isEnglish && { isEnglish }) };
  }
  const numbered = /^color\s*(\d{1,2})$/i.exec(text);
  const color = numbered ? INDEXED_COLORS[Number(numbered[1]) - 1] : COLORS[text.toLowerCase()];
  if (color) return { kind: "mark", color };
  // Algarismos chineses e japoneses: mostramos os nossos.
  if (/^dbnum\d$/i.test(text)) return { kind: "mark" };
  throw new FormatCodeError(`[${text}] não é uma cor, uma condição nem uma contagem de horas.`);
}

function createSection(found: readonly (FormatToken | Mark)[]): FormatSection {
  let tokens: FormatToken[] = [...found];
  const looks: Pick<FormatSection, "color" | "condition" | "isEnglish"> = {};
  for (const token of found) {
    if (token.kind !== "mark" || !("color" in token || "condition" in token || "isEnglish" in token || "system" in token)) continue;
    if (token.color) looks.color = token.color;
    if (token.condition) looks.condition = token.condition;
    if (token.isEnglish) looks.isEnglish = true;
    if (token.system) tokens = tokenize(token.system)[0]!.map((part) => ({ ...part, start: token.start, end: token.end }) as FormatToken);
  }
  const has = (kind: FormatToken["kind"]) => tokens.some((token) => token.kind === kind);
  const layout = { grouped: false, shift: 0 };

  if (has("text")) {
    if (has("digit") || has("date") || has("general")) throw new FormatCodeError("O @, que representa o texto, não se mistura com números nem datas.");
    return { type: "text", tokens, layout, ...looks };
  }
  if (has("date") || has("half")) return { type: "date", tokens: readDateTokens(tokens), layout, ...looks };
  if (has("general")) {
    if (has("digit")) throw new FormatCodeError("General não se mistura com 0, # e ?.");
    return { type: "general", tokens, layout, ...looks };
  }
  if (!has("digit")) {
    if (has("exponent")) throw new FormatCodeError('Escreva os textos entre aspas: "E".');
    return { type: "literal", tokens, layout, ...looks };
  }
  if (tokens.filter(({ kind }) => kind === "point").length > 1) throw new FormatCodeError("Só cabe um separador decimal em cada parte.");
  if (tokens.filter(({ kind }) => kind === "exponent").length > 1) throw new FormatCodeError("Só cabe um expoente em cada parte.");
  const type = has("exponent") ? "scientific" : isFraction(tokens) ? "fraction" : "number";
  if (type === "scientific" && tokens.findIndex(({ kind }) => kind === "point") > tokens.findIndex(({ kind }) => kind === "exponent")) throw new FormatCodeError("O expoente não tem casas decimais.");
  if (type === "fraction" && has("point")) throw new FormatCodeError("Uma fração não tem casas decimais.");
  if (type === "scientific" && tokens[tokens.findIndex(({ kind }) => kind === "exponent") + 1]?.kind !== "digit") throw new FormatCodeError("Falta o expoente, como em 0.00E+00.");
  return { type, tokens, layout: readLayout(tokens), ...looks };
}

/** Uma barra entre dois números, e não em um texto como `0" km/h"`. */
function isFraction(tokens: readonly FormatToken[]): boolean {
  const slash = tokens.findIndex(({ kind }) => kind === "slash");
  const isNumber = (token: FormatToken | undefined) => token?.kind === "digit" || (token?.kind === "literal" && /^\d$/.test(token.text));
  return slash > 0 && tokens.slice(0, slash).some(({ kind }) => kind === "digit") && isNumber(tokens[slash + 1]);
}

function readLayout(tokens: readonly FormatToken[]): DigitLayout {
  let shift = 0;
  let grouped = false;
  const exponent = tokens.findIndex(({ kind }) => kind === "exponent");
  const main = exponent < 0 ? tokens : tokens.slice(0, exponent);
  const point = main.findIndex(({ kind }) => kind === "point");
  const lastDigit = main.findLastIndex(({ kind }) => kind === "digit");
  const integers = point < 0 ? main : main.slice(0, point);
  const lastInteger = integers.findLastIndex(({ kind }) => kind === "digit");
  const firstInteger = integers.findIndex(({ kind }) => kind === "digit");
  main.forEach(({ kind }, index) => {
    if (kind === "percent") shift += 2;
    if (kind !== "comma") return;
    // Entre algarismos, a vírgula separa os milhares. Depois do último, divide por mil.
    if (index > firstInteger && index < lastInteger && firstInteger >= 0) grouped = true;
    else if ((index > lastInteger && lastInteger >= 0 && index < integers.length) || index > lastDigit) shift -= 3;
  });
  return { grouped, shift };
}

/** Decide se cada `m` é mês ou minuto e junta as frações de segundo. */
function readDateTokens(tokens: readonly FormatToken[]): FormatToken[] {
  const dates = tokens.filter((token) => token.kind === "date");
  const result: FormatToken[] = [];
  for (let index = 0; index < tokens.length; index++) {
    const token = tokens[index]!;
    if (token.kind === "date" && token.unit === "month" && token.length <= 2) {
      const place = dates.indexOf(token);
      const isMinute = dates[place - 1]?.unit === "hour" || dates[place + 1]?.unit === "second";
      result.push(isMinute ? { ...token, unit: "minute" } : token);
    } else if (token.kind === "point" && isZero(tokens[index + 1])) {
      let length = 1;
      while (isZero(tokens[index + length + 1])) length++;
      if (length > 3 || !dates.some(({ unit }) => unit === "second")) throw new FormatCodeError("As frações de segundo têm até três casas, como em ss.000.");
      result.push({ kind: "date", unit: "fraction", length, start: token.start, end: tokens[index + length]!.end });
      index += length;
    } else if (token.kind === "digit" || token.kind === "exponent" || token.kind === "general") {
      throw new FormatCodeError("Uma data ou hora não se mistura com 0, # e ?. Escreva os textos entre aspas.");
    } else if (token.kind === "point" || token.kind === "comma" || token.kind === "slash" || token.kind === "percent") {
      result.push({ kind: "literal", text: { point: ".", comma: ",", slash: "/", percent: "%" }[token.kind], start: token.start, end: token.end });
    } else result.push(token);
  }
  return result;
}

const isZero = (token: FormatToken | undefined): boolean => token?.kind === "digit" && token.char === "0";

/** O que um formato mostra de um momento. `null` se ele não for de data nem de hora. */
export interface MomentParts {
  date: boolean;
  time: boolean;
  /** Conta horas além de 24, como `[h]:mm`. */
  elapsed: boolean;
}

export function momentParts(format: NumericFormat | undefined): MomentParts | null {
  if (format?.type === "date") return { date: true, time: false, elapsed: false };
  if (format?.type !== "custom") return null;
  const [section] = parseFormatCode(format.code)?.numbers ?? [];
  if (section?.type !== "date") return null;
  const shows = (...units: DateUnit[]) => section.tokens.some((token) => token.kind === "date" && units.includes(token.unit));
  return {
    date: shows("year", "month", "day"),
    time: shows("hour", "minute", "second"),
    elapsed: section.tokens.some((token) => token.kind === "date" && token.elapsed),
  };
}

/** O formato para um total. Em `hh:mm`, 25 horas somadas apareceriam como 01:00. */
export function totalFormat(format: NumericFormat): NumericFormat {
  const moment = momentParts(format);
  if (format.type !== "custom" || !moment || moment.date || moment.elapsed) return format;
  const showsSeconds = parseFormatCode(format.code)!.numbers[0]!.tokens.some((token) => token.kind === "date" && token.unit === "second");
  return { type: "custom", code: showsSeconds ? "[h]:mm:ss" : "[h]:mm" };
}

/** Diz se o formato mostra 0,1 como 10%. */
export function isPercent(format: NumericFormat | undefined): boolean {
  if (format?.type !== "custom") return format?.type === "percent";
  const [section] = parseFormatCode(format.code)?.numbers ?? [];
  return section?.type === "number" && section.tokens.filter(({ kind }) => kind === "percent").length === 1;
}
