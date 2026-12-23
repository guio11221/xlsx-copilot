import { previewWorkbook, type WorkbookSpec } from "@xlsx-copilot/core";
import { memo, useMemo } from "react";
import { ChartLayer } from "../chart/ChartLayer.tsx";
import { CellLayer } from "../grid/CellLayer.tsx";
import { indexCells } from "../grid/cells.ts";
import { createMetrics } from "../grid/metrics.ts";

const ZOOM = 0.45;
/** O bastante para encher a miniatura; o que passar é cortado. */
const VIEW = { firstRow: 1, lastRow: 22, firstCol: 1, lastCol: 10 };
const WHOLE = { left: 0, top: 0, right: 600, bottom: 200 };
const NO_PROBLEMS: ReadonlySet<string> = new Set();

/** A primeira aba em tamanho reduzido, desenhada pela mesma grade do editor. */
export const Thumbnail = memo(function Thumbnail({ spec }: { spec: WorkbookSpec }) {
  const { cells, metrics, charts } = useMemo(() => {
    const sheet = previewWorkbook(spec).sheets[0]!;
    return { cells: indexCells(sheet), metrics: createMetrics(sheet, ZOOM), charts: sheet.charts };
  }, [spec]);
  return (
    <div className="thumbnail" aria-hidden="true">
      <CellLayer cells={cells} metrics={metrics} view={VIEW} gridlines problemCells={NO_PROBLEMS} />
      <ChartLayer charts={charts} metrics={metrics} visible={WHOLE} />
    </div>
  );
});
