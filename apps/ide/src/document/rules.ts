import { adjustFormula, EXCEL, formatRuleRange, fromPortuguese, mapReferences, parseAddress, parseRuleRange, serialToMoment, toPortuguese, type Area, type ConditionalFormat, type ReferenceChange, type Validation } from "@xlsx-copilot/core";
import { covers, intersects } from "./areas.ts";
import { parseFreeInput } from "./input.ts";

export type Rule = ConditionalFormat | Validation;

const FORMULAS = ["value", "other", "formula", "source"] as const;

/** Troca as fórmulas de uma regra. Devolve a mesma se nenhuma mudar. */
export function mapRuleFormulas<R extends Rule>(rule: R, edit: (formula: string) => string): R {
  let next: Record<string, unknown> = rule;
  for (const field of FORMULAS) {
    const formula = (rule as Record<string, unknown>)[field];
    if (typeof formula !== "string") continue;
    const edited = edit(formula);
    if (edited !== formula) next = { ...next, [field]: edited };
  }
  return next as R;
}

/** Muda uma regra de lugar. As fórmulas dela valem para o canto do intervalo, e se deslocam com ele. */
function reanchor<R extends Rule>(rule: R, from: Area, to: Area): R {
  const rows = to.top - from.top;
  const cols = to.left - from.left;
  const range = formatRuleRange(to);
  const moved = rows === 0 && cols === 0 ? rule : mapRuleFormulas(rule, (formula) => adjustFormula(formula, { kind: "copy", rows, cols }));
  return moved.range === range ? moved : { ...moved, range };
}

/**
 * Se uma fórmula de regra acompanha células recortadas. Uma referência relativa é
 * à própria célula da regra, que não saiu do lugar.
 */
export function followsMove(formula: string): boolean {
  let isFixed = true;
  mapReferences(formula, (from, to) => {
    if (![from, to ?? from].every((ref) => ref.fixedCol && ref.fixedRow)) isFixed = false;
    return "";
  });
  return isFixed;
}

const SIDES = { row: { start: "top", end: "bottom", near: "left", far: "right" }, col: { start: "left", end: "right", near: "top", far: "bottom" } } as const;

/** Acompanha uma mudança na aba das regras: o intervalo e as fórmulas de cada uma. */
export function moveRules<R extends Rule>(rules: readonly R[], change: ReferenceChange, sheet: string): R[] {
  const place = { changedSheet: sheet, formulaSheet: sheet };
  const adjust = (rule: R) => mapRuleFormulas(rule, (formula) => (change.kind === "move" && !followsMove(formula) ? formula : adjustFormula(formula, change, place)));
  return rules.flatMap((rule) => {
    const area = parseRuleRange(rule.range);
    if (!area || change.kind === "copy" || change.kind === "move") return [adjust(rule)];
    if (change.kind === "extend") {
      // A regra das colunas de uma tabela vale também para as linhas novas dela.
      const grows = area.bottom === change.lastRow && area.top <= change.lastRow && area.left >= change.across.from && area.right <= change.across.to;
      return [grows ? { ...adjust(rule), range: formatRuleRange({ ...area, bottom: area.bottom + change.count }) } : adjust(rule)];
    }
    const { axis, at, count, across } = change;
    const { start, end, near, far } = SIDES[axis];
    // Mover só um pedaço do intervalo o deixaria torto.
    if (area[end] < at || (across && (area[near] < across.from || area[far] > across.to))) return [adjust(rule)];
    const max = axis === "row" ? EXCEL.maxRows : EXCEL.maxColumns;
    if (change.kind === "insert") {
      const next = { ...area, [start]: area[start] >= at ? area[start] + count : area[start], [end]: Math.min(area[end] + count, max) };
      return next[start] > max ? [] : [{ ...adjust(rule), range: formatRuleRange(next) }];
    }
    const last = at + count - 1;
    if (area[start] >= at && area[end] <= last) return [];
    // Sem o canto, as fórmulas passam a valer para a primeira célula que sobrou.
    const cut = area[start] >= at && area[start] <= last ? { ...area, [start]: last + 1 } : area;
    const kept = adjust(reanchor(rule, area, cut));
    // Uma coluna inteira continua inteira: o Excel põe linhas novas no fim.
    const isWhole = area[end] === max;
    const next = { ...area, [start]: cut[start] > last ? cut[start] - count : cut[start], [end]: isWhole ? max : area[end] > last ? area[end] - count : at - 1 };
    return [{ ...kept, range: formatRuleRange(next) }];
  });
}

/** Tira as regras de uma área. As que passam dela continuam no que sobrar. */
export function clearRules<R extends Rule>(rules: readonly R[], area: Area): R[] {
  return rules.flatMap((rule) => {
    const own = parseRuleRange(rule.range);
    if (!own || !intersects(own, area)) return [rule];
    if (covers(area, own)) return [];
    const middle = { top: Math.max(own.top, area.top), bottom: Math.min(own.bottom, area.bottom) };
    const rest = [
      { ...own, bottom: area.top - 1 },
      { ...own, ...middle, right: area.left - 1 },
      { ...own, ...middle, left: area.right + 1 },
      { ...own, top: area.bottom + 1 },
    ].filter((part) => part.top <= part.bottom && part.left <= part.right);
    return rest.map((part) => reanchor(rule, own, part));
  });
}

export const ruleTouches = (rule: Rule, area: Area): boolean => {
  const own = parseRuleRange(rule.range);
  return own !== null && intersects(own, area);
};

/** Lê um intervalo digitado: `b2`, `$B$2:B50`, `B:B` ou `3:5`. `null` se não for um. */
export function readRange(text: string): Area | null {
  const plain = text.replace(/[\s$]/g, "").toUpperCase();
  const lines = /^(?:([A-Z]{1,3}):([A-Z]{1,3})|(\d+):(\d+))$/.exec(plain);
  const [first, second = first] = lines ? (lines[1] ? [`${lines[1]}1`, `${lines[2]}${EXCEL.maxRows}`] : [`A${lines[3]}`, `XFD${lines[4]}`]) : plain.split(":");
  const [from, to] = [parseAddress(first ?? ""), parseAddress(second ?? "")];
  if (!from || !to || plain.split(":").length > 2) return null;
  return { top: Math.min(from.row, to.row), left: Math.min(from.col, to.col), bottom: Math.max(from.row, to.row), right: Math.max(from.col, to.col) };
}

/**
 * Converte o que foi digitado em uma regra na fórmula dela, como se fosse em uma
 * célula: `10`, `Sul`, `31/12/2026`, `14:30`, `10%` ou `=A1*2`.
 */
export function toRuleFormula(text: string): string {
  const trimmed = text.trim();
  if (/^=./s.test(trimmed)) return fromPortuguese(trimmed.slice(1).trim());
  const { value = "", format } = parseFreeInput(trimmed, undefined);
  if (typeof value === "number") {
    const moment = trimmed.includes(":") && value < 1 ? /^(\d+):(\d+)(?::(\d+))?/.exec(serialToMoment(value)?.time ?? "") : null;
    return moment ? `TIME(${Number(moment[1])},${Number(moment[2])},${Number(moment[3] ?? 0)})` : String(value).toUpperCase();
  }
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  const date = format?.type === "date" && /^(\d+)-(\d+)-(\d+)$/.exec(value);
  return date ? `DATE(${date.slice(1).map(Number).join(",")})` : `"${value.replaceAll('"', '""')}"`;
}

/** O inverso de `toRuleFormula`. Com `asDate`, um número solto é mostrado como a data que ele é. */
export function fromRuleFormula(formula: string, kind?: Validation["type"]): string {
  const pad = (part: string | number) => String(part).padStart(2, "0");
  const date = /^DATE\((\d+),(\d+),(\d+)\)$/.exec(formula);
  if (date && Number(date[1]) >= 1900 && Number(date[2]) <= 12 && Number(date[3]) <= 31) return `${pad(date[3]!)}/${pad(date[2]!)}/${date[1]}`;
  const time = /^TIME\((\d+),(\d+),(\d+)\)$/.exec(formula);
  if (time && Number(time[1]) < 24 && Number(time[2]) < 60 && Number(time[3]) < 60) return `${pad(time[1]!)}:${pad(time[2]!)}${Number(time[3]) ? `:${pad(time[3]!)}` : ""}`;
  if (/^-?\d+(\.\d+)?(E[+-]?\d+)?$/i.test(formula)) {
    const moment = kind === "date" || kind === "time" ? serialToMoment(Number(formula)) : null;
    if (moment?.date && kind === "date") return moment.date.split("-").reverse().join("/");
    if (moment && kind === "time" && Number(formula) < 1) return moment.time;
    return formula.replace(".", ",");
  }
  if (formula === "TRUE" || formula === "FALSE") return formula === "TRUE" ? "VERDADEIRO" : "FALSO";
  const text = /^"((?:[^"]|"")*)"$/.exec(formula)?.[1]?.replaceAll('""', '"');
  // Um texto que seria lido como outra coisa continua na forma de fórmula.
  if (text !== undefined && text !== "" && toRuleFormula(text) === formula) return text;
  return `=${toPortuguese(formula)}`;
}
