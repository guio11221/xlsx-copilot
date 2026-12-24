import { displayCell, formatAddress, type Area, type CellStyle } from "@xlsx-copilot/core";
import { memo, type CSSProperties } from "react";
import { intersects } from "../document/areas.ts";
import type { GridCell, SheetCells } from "./cells.ts";
import { measureText } from "./measure.ts";
import type { Metrics } from "./metrics.ts";
import { fontFamilyOf, fontOf, fontSizeOf, isBold, isItalic, lineHeightOf, linesOf, PADDING, verticalAlignOf } from "./text.ts";

export interface View {
  firstRow: number;
  lastRow: number;
  firstCol: number;
  lastCol: number;
}

interface CellLayerProps {
  cells: SheetCells;
  metrics: Metrics;
  view: View;
  gridlines: boolean;
  problemCells: ReadonlySet<string>;
}

/**
 * O conteúdo visível da planilha. Só cria elementos para células que existem;
 * as vazias são só as linhas de grade. Fica separado da seleção para não ser
 * redesenhado a cada seta do teclado.
 */
export const CellLayer = memo(function CellLayer({ cells, metrics, view, gridlines, problemCells }: CellLayerProps) {
  const { rows, cols } = metrics;
  const { firstRow, lastRow, firstCol, lastCol } = view;
  const top = rows.startOf(firstRow);
  const left = cols.startOf(firstCol);
  const height = rows.endOf(lastRow) - top;
  const width = cols.endOf(lastCol) - left;
  const shownRows = rows.shown(firstRow, lastRow);

  return (
    <>
      {gridlines && (
        <div aria-hidden="true">
          {shownRows.map((row) => (
            <div key={row} className="gridline" style={{ left, width, top: rows.endOf(row) - 1, height: 1 }} />
          ))}
          {cols.shown(firstCol, lastCol).map((col) => (
            <div key={-col} className="gridline" style={{ top, height, left: cols.endOf(col) - 1, width: 1 }} />
          ))}
        </div>
      )}
      {shownRows.map((row) => {
        const line = cells.inRow(row).filter((cell) => cell.col >= firstCol && cell.col <= lastCol && !cells.hiddenColumns.has(cell.col) && !cells.mergeAt(cell));
        if (line.length === 0) return null;
        return (
          <div key={row} role="row" aria-rowindex={row}>
            {line.map((cell) => (
              <Cell key={cell.col} cell={cell} metrics={metrics} cells={cells} hasProblem={problemCells.has(formatAddress(cell))} />
            ))}
          </div>
        );
      })}
      {/* Uma área mesclada aparece mesmo que a primeira célula dela esteja fora da tela. */}
      {cells.merges
        .filter((merge) => intersects(merge, { top: firstRow, bottom: lastRow, left: firstCol, right: lastCol }) && rows.endOf(merge.bottom) > rows.startOf(merge.top) && cols.endOf(merge.right) > cols.startOf(merge.left))
        .map((merge) => {
          const cell = mergedCell(merge, cells);
          const address = formatAddress(cell);
          return (
            <div key={address} role="row" aria-rowindex={merge.top}>
              <Cell cell={cell} metrics={metrics} cells={cells} hasProblem={problemCells.has(address)} merge={merge} gridlines={gridlines} />
            </div>
          );
        })}
    </>
  );
});

/**
 * A célula que representa uma área mesclada. As bordas de baixo e da direita são
 * as das células das pontas, como no arquivo; sem uma própria, vale a da primeira.
 */
function mergedCell({ top, left, bottom, right }: Area, cells: SheetCells): GridCell {
  const first = cells.at({ row: top, col: left }) ?? { row: top, col: left, role: "free" as const, value: null };
  const at = (row: number, col: number) => {
    const style = cells.at({ row, col })?.style;
    return style?.borders ? style : first.style;
  };
  const sources = { top: first.style, right: at(top, right), bottom: at(bottom, left), left: first.style };
  const borders = SIDES.filter((side) => sources[side]?.borders?.includes(side));
  if (borders.length === 0 && !first.style?.borders) return first;
  const borderLines = Object.fromEntries(borders.flatMap((side) => (sources[side]?.borderLines?.[side] ? [[side, sources[side].borderLines[side]]] : [])));
  return { ...first, style: { ...first.style, borders, borderLines } };
}

const SIDES = ["top", "right", "bottom", "left"] as const;
const BORDER_WIDTHS = { thin: 1, medium: 2, thick: 3, dashed: 1, dotted: 1, double: 3 };

/**
 * As bordas escolhidas, para o CSS da célula. A linha entre duas células é o
 * último pixel da primeira: a fina fica nela, e as mais largas, em volta.
 */
function borderStyle(style: CellStyle): CSSProperties {
  const css: Record<string, string> = {};
  for (const side of style.borders ?? []) {
    const { style: stroke = "thin", color = "#000000" } = style.borderLines?.[side] ?? {};
    const width = BORDER_WIDTHS[stroke];
    const isStart = side === "top" || side === "left";
    css[`--${side}`] = `${width}px ${["dashed", "dotted", "double"].includes(stroke) ? stroke : "solid"} ${color}`;
    css[`--${side}-at`] = `${width === 3 || (width === 2 && isStart) ? -2 : -1}px`;
  }
  return css;
}

interface CellProps {
  cell: GridCell;
  metrics: Metrics;
  cells: SheetCells;
  hasProblem: boolean;
  merge?: Area;
  gridlines?: boolean;
}

function Cell({ cell, metrics, cells, hasProblem, merge, gridlines }: CellProps) {
  const { rows, cols, zoom } = metrics;
  const { style } = cell;
  const width = merge ? cols.endOf(merge.right) - cols.startOf(merge.left) : cols.sizeOf(cell.col);
  const height = merge ? rows.endOf(merge.bottom) - rows.startOf(merge.top) : rows.sizeOf(cell.row);
  const size = fontSizeOf(cell) * (4 / 3) * zoom;
  const align = style?.align ?? defaultAlign(cell);

  const lines = linesOf(cell, Math.round(width / zoom));
  // Sem a quebra de texto, o Excel mostra tudo em uma linha só.
  const shown = displayCell(cell.value, cell.format);
  let text = lines ? lines.join("\n") : shown.text.replace(/[\r\n]+/g, "");
  let extent = width;
  // Sobre células com cor própria, o texto avança sem esconder a cor.
  let hidesGridlines = true;
  if (text && !lines) {
    const needed = measureText(text, fontOf(cell, zoom)) + PADDING * 2 + 1;
    // Só textos avançam sobre as vizinhas vazias. Um número cortado enganaria.
    if (needed > width && typeof cell.value === "number") text = "#".repeat(Math.max(Math.floor((width - PADDING * 2) / measureText("#", fontOf(cell, zoom))), 1));
    else if (needed > width && typeof cell.value === "string" && align === "left" && !merge) {
      for (let col = cell.col + 1; extent < needed && col <= cols.count && !cells.isFilled({ row: cell.row, col }) && !cells.mergeAt({ row: cell.row, col }); col++) {
        extent += cols.sizeOf(col);
        if (cells.at({ row: cell.row, col })?.style) hidesGridlines = false;
      }
    } else if (shown.fill && needed < width) {
      // O formato pede para encher a célula, como o R$ contábil, encostado na esquerda.
      const { at, char } = shown.fill;
      const times = Math.floor((width - needed) / Math.max(measureText(char, fontOf(cell, zoom)), 1));
      text = text.slice(0, at) + char.repeat(times) + text.slice(at);
    }
  }

  const css: CSSProperties = {
    left: cols.startOf(cell.col),
    top: rows.startOf(cell.row),
    width,
    height,
    fontSize: size,
    lineHeight: `${lines ? lineHeightOf(fontSizeOf(cell)) * zoom : Math.min(height - 1, Math.round(size * 1.32))}px`,
    ...(style?.font && { fontFamily: fontFamilyOf(style) }),
    // Como no Excel, a cor do formato vale mais que a da letra.
    ...((shown.color ?? style?.color) && { color: shown.color ?? style?.color }),
    ...(style?.fill && { backgroundColor: style.fill }),
    ...(cell.bar && { backgroundImage: `linear-gradient(to right, ${cell.bar.color}, color-mix(in srgb, ${cell.bar.color} 25%, #fff))`, backgroundSize: `${cell.bar.size * 100}% calc(100% - 3px)` }),
    ...(style?.borders && borderStyle(style)),
  };
  const classes = ["cell", cell.role, align, `v-${verticalAlignOf(cell)}`];
  if (merge) classes.push("merged");
  if (merge && gridlines) classes.push("lined");
  if (isBold(cell)) classes.push("bold");
  if (isItalic(cell)) classes.push("italic");
  if (style?.underline) classes.push("underline");
  if (style?.strike) classes.push("strike");
  if (style?.fill) classes.push("filled");
  if (cell.bar) classes.push("with-bar");
  if (style?.borders) classes.push("own-borders");
  if (hasProblem) classes.push("problem");

  return (
    <div
      role="gridcell"
      aria-colindex={cell.col}
      {...(merge && { "aria-colspan": merge.right - merge.left + 1, "aria-rowspan": merge.bottom - merge.top + 1 })}
      data-address={formatAddress(cell)}
      className={classes.join(" ")}
      style={css}
    >
      {text && (
        <span
          className={extent > width ? "cell-text overflowing" : "cell-text"}
          style={{
            width: extent - 1,
            // Um texto mais alto que a célula mostra o começo, e não o fim.
            maxHeight: height - 1,
            // Como no Excel, as linhas de grade somem sob o texto que avança.
            ...(extent > width && hidesGridlines && { background: `linear-gradient(to right, transparent ${width - 1}px, #fff ${width - 1}px)` }),
          }}
        >
          {text}
        </span>
      )}
    </div>
  );
}

function defaultAlign({ align, value }: GridCell): "left" | "center" | "right" {
  if (align === "right" || typeof value === "number") return "right";
  // O Excel centraliza valores lógicos e erros.
  return typeof value === "boolean" || (typeof value === "object" && value) ? "center" : "left";
}
