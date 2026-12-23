import type { NumericFormat } from "@xlsx-copilot/spec";
import type { AnalyzedChart, ChartArea } from "../analysis/charts.ts";
import type { Area, Position } from "../excel/address.ts";
import { formatAddress } from "../excel/address.ts";
import { displayValue } from "../excel/display.ts";
import type { CellReader } from "../formula/range-view.ts";
import { printReference } from "../formula/print.ts";
import { printSheetPrefix } from "../formula/sheet-ref.ts";
import { isError, type CellValue } from "../formula/values.ts";
import { chartColor } from "./chart-colors.ts";
import type { ChartData, CompiledCell, CompiledChart, CompiledChartSeries, CompiledSheet } from "./compiled.ts";

/** Até aqui, uma marca em cada ponto ajuda a ler a linha. */
const MAX_MARKED_POINTS = 24;

/** Lê os dados dos gráficos de cada aba, com todas as células já calculadas. */
export function compileCharts(
  sheets: readonly { name: string; charts: readonly AnalyzedChart[] }[],
  states: readonly { cells: readonly CompiledCell[]; reader: CellReader }[],
  visibility: readonly Pick<CompiledSheet, "hiddenRows" | "hiddenColumns">[],
): CompiledChart[][] {
  // Organizar as células de uma aba só vale a pena se algum gráfico a usar.
  const formats = new Map<number, Map<string, NumericFormat>>();
  const formatAt = (sheet: number, position: Position): NumericFormat | undefined => {
    let found = formats.get(sheet);
    if (!found) formats.set(sheet, (found = new Map(states[sheet]!.cells.flatMap((cell) => (cell.format ? [[formatAddress(cell), cell.format] as const] : [])))));
    return found.get(formatAddress(position));
  };
  const read = ({ sheet, area }: ChartArea): ChartData<CellValue> => {
    const { reader } = states[sheet]!;
    const { hiddenRows, hiddenColumns } = visibility[sheet]!;
    // O nome da série e uma célula sozinha valem mesmo escondidos.
    const isSingle = area.top === area.bottom && area.left === area.right;
    const shown = positionsOf(area).filter(({ row, col }) => isSingle || !(hiddenRows.has(row) || hiddenColumns.has(col)));
    const format = formatAt(sheet, { row: area.top, col: area.left });
    return { ref: printSheetPrefix(sheets[sheet]!.name) + absolute(area), values: shown.map(({ row, col }) => reader.at(row, col)), ...(format && { format }) };
  };

  return sheets.map(({ charts }) =>
    charts.map(({ source, origin, categories, series: found }): CompiledChart => {
      const isRound = source.type === "pie" || source.type === "doughnut";
      // Só a primeira série vira fatias.
      const series = (isRound ? found.slice(0, 1) : found).map(({ source: { name = "", color, pointColors = [] }, index, name: nameArea, values }): CompiledChartSeries => {
        const data = read(values);
        const nameData = nameArea && read(nameArea);
        return {
          ...data,
          values: data.values.map(toPoint),
          name: nameData ? displayValue(nameData.values[0]!, nameData.format) : name || `Série ${index + 1}`,
          ...(nameData && { nameRef: nameData.ref }),
          color: color ?? chartColor(index),
          ...(isRound && { pointColors: data.values.map((_, point) => pointColors[point] ?? chartColor(point)) }),
        };
      });
      const { title, categoryTitle, valueTitle } = source;
      const canStack = !isRound && source.type !== "scatter";
      const axisFormat = source.stack === "percent" && canStack ? ({ type: "percent", decimals: 0 } as const) : roundedFormat(series);
      const labelFormat = roundedFormat(series);
      const categoryData = categories && read(categories);
      const categoryFormat = source.type === "scatter" && categoryData ? roundedFormat([{ ...categoryData, values: categoryData.values.map(toPoint) }]) : categoryData?.format;
      return {
        id: source.id,
        type: source.type,
        ...(source.stack && canStack && { stack: source.stack }),
        ...(title && { title }),
        origin,
        offset: source.offset ?? { x: 0, y: 0 },
        width: source.width,
        height: source.height,
        categories: categoryData,
        series,
        legend: source.legend ?? (isRound || series.length > 1 ? "bottom" : "none"),
        labels: source.labels ?? false,
        ...(categoryTitle && { categoryTitle }),
        ...(valueTitle && { valueTitle }),
        firstAtBottom: source.firstAtBottom ?? false,
        markers: source.type === "scatter" || series.every(({ values }) => values.length <= MAX_MARKED_POINTS),
        ...(axisFormat && { axisFormat }),
        ...(labelFormat && { labelFormat }),
        ...(categoryFormat && { categoryFormat }),
      };
    }),
  );
}

function positionsOf({ top, left, bottom, right }: Area): Position[] {
  const length = Math.max(bottom - top, right - left) + 1;
  return Array.from({ length }, (_, index) => (left === right ? { row: top + index, col: left } : { row: top, col: left + index }));
}

function absolute({ top, left, bottom, right }: Area): string {
  const corner = (row: number, col: number) => printReference({ row, col, fixedRow: true, fixedCol: true });
  return top === bottom && left === right ? corner(top, left) : `${corner(top, left)}:${corner(bottom, right)}`;
}

/** Como no Excel: uma célula vazia ou com erro interrompe a linha, e um texto vale zero. */
function toPoint(value: CellValue): number | null {
  if (typeof value === "number") return value;
  return value === null || isError(value) ? null : 0;
}

/** O formato da primeira série, sem os centavos quando os valores são grandes: em um gráfico eles só atrapalham. */
function roundedFormat(series: readonly ChartData<number | null>[]): NumericFormat | undefined {
  const format = series[0]?.format;
  if (!format || format.type === "date" || format.type === "custom") return format;
  const largest = series.reduce((max, { values }) => values.reduce<number>((current, value) => Math.max(current, Math.abs(value ?? 0)), max), 0);
  return largest >= (format.type === "percent" ? 0.1 : 10) ? { ...format, decimals: 0 } : format;
}
