import { isSameSheet, parseChartRange, type CompiledChart } from "@xlsx-copilot/core";
import type { HighlightedReference } from "../editing/references.ts";

const CATEGORIES = "#7a3db8";

/** De onde vêm os dados do gráfico selecionado, para contornar as células com a cor de cada série. */
export function findChartReferences(chart: CompiledChart | undefined, shownSheet: string): HighlightedReference[] {
  if (!chart) return [];
  const sources = [
    ...(chart.categories ? [{ ref: chart.categories.ref, color: CATEGORIES }] : []),
    ...chart.series.flatMap(({ ref, nameRef, color }) => [{ ref, color }, ...(nameRef ? [{ ref: nameRef, color }] : [])]),
  ];
  return sources.flatMap(({ ref, color }) => {
    const start = ref.lastIndexOf("!") + 1;
    const range = parseChartRange(ref.slice(0, start) + ref.slice(start).replaceAll("$", ""));
    return range?.sheet && isSameSheet(range.sheet, shownSheet) ? [{ area: range.area, sheet: range.sheet, color }] : [];
  });
}
