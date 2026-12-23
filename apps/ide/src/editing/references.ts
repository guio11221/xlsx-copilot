import {
  EXCEL,
  formatAddress,
  fromPortuguese,
  FormulaSyntaxError,
  FUNCTIONS,
  isSameSheet,
  mapReferences,
  parseFormula,
  printReference,
  printSheetPrefix,
  referencedRanges,
  type Area,
  type CellReference,
  type FunctionName,
} from "@xlsx-copilot/core";

export interface HighlightedReference {
  area: Area;
  color: string;
  /** `null` é a aba da própria fórmula. */
  sheet: string | null;
}

/** Cores das referências, na ordem em que aparecem na fórmula. */
const COLORS = ["#1c5fc4", "#b3261e", "#7a3db8", "#1b7a3d", "#b3541e", "#0f7a80"];

/** @example formatArea({ top: 1, left: 1, bottom: 3, right: 2 }) // "A1:B3" */
export function formatArea({ top, left, bottom, right }: Area): string {
  const from = formatAddress({ row: top, col: left });
  const to = formatAddress({ row: bottom, col: right });
  return from === to ? from : `${from}:${to}`;
}

/** Áreas citadas na fórmula em edição. A mesma área repete a mesma cor. */
export function findReferences(text: string): HighlightedReference[] {
  if (!text.startsWith("=")) return [];
  const found = new Map<string, { area: Area; sheet: string | null }>();
  mapReferences(text, (from, to, _position, sheet) => {
    const end = to ?? from;
    const area = {
      top: Math.min(from.row, end.row),
      left: Math.min(from.col, end.col),
      bottom: Math.max(from.row, end.row),
      right: Math.max(from.col, end.col),
    };
    found.set(`${sheet?.name.toLowerCase() ?? ""}!${formatArea(area)}`, { area, sheet: sheet?.name ?? null });
    return "";
  });
  return [...found.values()].map((reference, index) => ({ ...reference, color: COLORS[index % COLORS.length]! }));
}

/** Diz se no ponto do cursor cabe um endereço, como depois de "(" ou "+". */
export function acceptsReference(text: string, caret: number): boolean {
  if (!text.startsWith("=") || isInsideQuotes(text, caret)) return false;
  return /[=(;,+\-*/^&<>:]\s*$/.test(text.slice(0, caret));
}

/** F4: alterna A1 → $A$1 → A$1 → $A1 na referência sob o cursor. */
export function cycleReference(text: string, caret: number): { text: string; caret: number } {
  const next = (ref: CellReference): CellReference => {
    const { fixedCol, fixedRow } = ref;
    if (!fixedCol && !fixedRow) return { ...ref, fixedCol: true, fixedRow: true };
    if (fixedCol && fixedRow) return { ...ref, fixedCol: false };
    return { ...ref, fixedCol: !fixedCol && fixedRow, fixedRow: false };
  };
  let moved = caret;
  const result = mapReferences(text, (from, to, { start, end }, sheet) => {
    if (caret < start || caret > end) return text.slice(start, end);
    const changed = (sheet?.prefix ?? "") + printReference(next(from)) + (to ? `:${printReference(next(to))}` : "");
    moved = start + changed.length;
    return changed;
  });
  return { text: result, caret: moved };
}

/** A função em volta do cursor e o argumento em que ele está, para mostrar a ajuda. */
export function functionAt(text: string, caret: number): { name: FunctionName; argument: number } | null {
  const open: { name: string; argument: number }[] = [];
  let quoted = false;
  for (let index = 0; index < Math.min(caret, text.length); index++) {
    const char = text[index];
    if (char === '"') quoted = !quoted;
    if (quoted) continue;
    if (char === "(") open.push({ name: /[\p{L}\d._]*$/u.exec(text.slice(0, index))![0], argument: 0 });
    else if (char === ")") open.pop();
    else if (char === ";" && open.length > 0) open.at(-1)!.argument++;
  }
  for (const { name, argument } of open.reverse()) {
    const english = fromPortuguese(`${name}(`).slice(0, -1);
    if (name && Object.hasOwn(FUNCTIONS, english)) return { name: english as FunctionName, argument };
  }
  return null;
}

/** Funções que começam com o que está sendo digitado, sem exigir acentos. */
export function suggestFunctions(text: string, caret: number): { start: number; names: FunctionName[] } | null {
  if (!text.startsWith("=") || isInsideQuotes(text, caret)) return null;
  const word = /(?<![\p{L}\d._$!])\p{L}[\p{L}.]*$/u.exec(text.slice(0, caret));
  // No meio de uma palavra, completar estragaria o resto dela.
  if (!word || /^[\p{L}\d._(]/u.test(text.slice(caret))) return null;
  const plain = (value: string) => value.normalize("NFD").replace(/\p{M}/gu, "").toUpperCase();
  const typed = plain(word[0]);
  const names = (Object.keys(FUNCTIONS) as FunctionName[]).filter((name) => plain(FUNCTIONS[name].portuguese).startsWith(typed));
  return names.length > 0 ? { start: word.index, names } : null;
}

/** Confere uma fórmula digitada. Parênteses esquecidos no fim são fechados, como no Excel. */
export function checkFormula(text: string, sheetNames: readonly string[]): { text: string; error: string | null } {
  if (!/^=./s.test(text)) return { text, error: null };
  const attempt = (candidate: string): string | null => {
    // As colunas citadas por nome são conferidas depois, com a tabela em mãos.
    const formula = fromPortuguese(candidate.slice(1)).replace(/\{[^{}]*\}/g, "A1");
    try {
      const expression = parseFormula(formula, { references: "cell" });
      const unknown = referencedRanges(expression).find(({ sheet }) => sheet !== undefined && !sheetNames.some((name) => isSameSheet(name, sheet)));
      return unknown ? `Não existe uma aba chamada "${unknown.sheet}".` : null;
    } catch (error) {
      if (error instanceof FormulaSyntaxError) return error.message;
      throw error;
    }
  };
  const error = attempt(text);
  if (error === null) return { text: matchSheetNames(text, sheetNames), error };
  const plain = text.replace(/"[^"]*"/g, "");
  const missing = plain.split("(").length - plain.split(")").length;
  const closed = text + ")".repeat(Math.max(missing, 0));
  return missing > 0 && attempt(closed) === null ? { text: matchSheetNames(closed, sheetNames), error: null } : { text, error };
}

/** Escreve os nomes das abas como elas se chamam: `vendas!A1` vira `Vendas!A1`. */
function matchSheetNames(text: string, sheetNames: readonly string[]): string {
  return mapReferences(text, (_from, _to, { start, end }, sheet) => {
    const name = sheet && sheetNames.find((other) => isSameSheet(other, sheet.name));
    return name ? printSheetPrefix(name) + text.slice(start + sheet.prefix.length, end) : text.slice(start, end);
  });
}

/** Dentro de um texto ou do nome de uma aba. */
function isInsideQuotes(text: string, caret: number): boolean {
  return /["']/.test(text.slice(0, caret).replace(/"[^"]*"|'[^']*'/g, ""));
}

/** Tira as linhas do fim da planilha, para `A1:A1048576` aparecer como `A:A` na caixa de nome. */
export function describeArea(area: Area): string {
  const [from, to] = [formatAddress({ row: 1, col: area.left }).slice(0, -1), formatAddress({ row: 1, col: area.right }).slice(0, -1)];
  if (area.top === 1 && area.bottom === EXCEL.maxRows) return area.right === EXCEL.maxColumns ? "Tudo" : `${from}:${to}`;
  if (area.left === 1 && area.right === EXCEL.maxColumns) return `${area.top}:${area.bottom}`;
  return formatArea(area);
}
