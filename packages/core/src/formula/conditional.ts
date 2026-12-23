import { aggregate } from "./aggregate.ts";
import { createCriterion, criterionKey, type Criterion } from "./criteria.ts";
import { cachedIndex, type RangeView } from "./range-view.ts";
import { isError, type CellValue } from "./values.ts";

/** Um intervalo e o critério que cada célula dele precisa atender. */
export interface Condition {
  range: RangeView;
  criterion: CellValue;
}

type Aggregation = "SUM" | "AVERAGE" | "MIN" | "MAX";

/** SUMIFS, AVERAGEIFS, MINIFS e MAXIFS: calcula as células em que todas as condições valem. */
export function aggregateIf(name: Aggregation, range: RangeView, conditions: Condition[]): CellValue {
  const tests = prepare(range, conditions);
  if (!Array.isArray(tests)) return tests;
  const chosen: { value: CellValue; isCell: true }[] = [];
  const candidates = findCandidates(tests);
  if (candidates) {
    for (const { row, col } of candidates) {
      if (tests.every(({ view, matches }) => matches(view.at(row, col)))) chosen.push({ value: range.at(row, col), isCell: true });
    }
    return aggregate(name, chosen);
  }
  for (const { row, col, value } of range.filled()) {
    if (tests.every(({ view, matches }) => matches(view.at(row, col)))) chosen.push({ value, isCell: true });
  }
  return aggregate(name, chosen);
}

/** COUNTIF e COUNTIFS. */
export function countIf(conditions: Condition[]): CellValue {
  const [first] = conditions as [Condition];
  const tests = prepare(first.range, conditions);
  if (!Array.isArray(tests)) return tests;
  // Só as células preenchidas são percorridas. Basta uma condição que recuse
  // as vazias para o resultado estar entre as preenchidas dela.
  const base = tests.find(({ matches }) => !matches(null));
  if (base) {
    let count = 0;
    for (const { row, col } of findCandidates(tests) ?? base.view.filled()) if (tests.every(({ view, matches }) => matches(view.at(row, col)))) count++;
    return count;
  }
  // Se todas aceitam vazias, como "<>x", conta tudo menos as que falham.
  const failed = new Set<number>();
  for (const { view, matches } of tests) {
    for (const { row, col, value } of view.filled()) if (!matches(value)) failed.add(row * view.cols + col);
  }
  return first.range.rows * first.range.cols - failed.size;
}

/** COUNTBLANK: vazias e textos sem nenhum caractere. */
export function countBlank(range: RangeView): number {
  let filled = 0;
  for (const { value } of range.filled()) if (value !== "") filled++;
  return range.rows * range.cols - filled;
}

interface Test extends Criterion {
  view: RangeView;
}

interface Place {
  row: number;
  col: number;
}

/**
 * As únicas células que podem atender a uma condição de igualdade, por um
 * índice. `null` se não houver uma, ou na primeira vez que a lista é usada.
 *
 * Um relatório com milhares de SUMIFS sobre a mesma lista a percorreria inteira
 * em cada um deles.
 */
function findCandidates(tests: Test[]): Place[] | null {
  let best: Place[] | null = null;
  for (const { view, keys } of tests) {
    const index = keys && cachedIndex(view, "criteria", () => groupByKey(view));
    if (!index) continue;
    const places = keys.flatMap((key) => index.get(key) ?? []);
    if (!best || places.length < best.length) best = places;
  }
  return best;
}

function groupByKey(view: RangeView): Map<string, Place[]> {
  const groups = new Map<string, Place[]>();
  for (const { row, col, value } of view.filled()) {
    if (value === null || isError(value)) continue;
    const key = criterionKey(value);
    const group = groups.get(key);
    if (group) group.push({ row, col });
    else groups.set(key, [{ row, col }]);
  }
  return groups;
}

function prepare(shape: RangeView, conditions: Condition[]) {
  const tests: Test[] = [];
  for (const { range, criterion } of conditions) {
    if (isError(criterion)) return criterion;
    if (range.rows !== shape.rows || range.cols !== shape.cols) return { error: "#VALUE!" } as const;
    tests.push({ view: range, ...createCriterion(criterion) });
  }
  return tests;
}
