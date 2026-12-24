import { columnLetter, EXCEL, type Area, type Position, type PreviewSheet } from "@xlsx-copilot/core";
import {
  useEffect,
  useEffectEvent,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
  type PointerEvent as ReactPointerEvent,
  type ReactNode,
  type RefObject,
} from "react";
import { ChartLayer, type ChartEvents } from "../chart/ChartLayer.tsx";
import { boxOfChart } from "../chart/place.ts";
import { Icon } from "../icons/Icon.tsx";
import type { HighlightedReference } from "../editing/references.ts";
import type { Axis } from "./axis.ts";
import { CellLayer, type View } from "./CellLayer.tsx";
import type { SheetCells } from "./cells.ts";
import { pixelsToPoints, pixelsToWidth, type Metrics } from "./metrics.ts";
import { clampPosition, isWholeColumns, isWholeRows, selectCell, selectLines, selectRange, type Selection } from "./selection.ts";

const HEADER_HEIGHT = 22;
const ROW_HEADER_WIDTH = 44;
/** Linhas e colunas desenhadas além das visíveis, para a rolagem não mostrar vazio. */
const OVERSCAN_ROWS = 12;
const OVERSCAN_COLS = 6;
/** Parte da tela que os painéis congelados podem ocupar. Mais que isso, não sobraria o que rolar. */
const MAX_FROZEN = 0.8;

interface GridProps {
  sheet: PreviewSheet;
  cells: SheetCells;
  metrics: Metrics;
  gridlines: boolean;
  selection: Selection;
  onSelect: (selection: Selection) => void;
  /**
   * Durante a digitação de uma fórmula, clicar em células insere o endereço em
   * vez de mudar a seleção. Devolve falso quando o clique deve selecionar.
   */
  onPoint: (area: Area, start: boolean) => boolean;
  /** Chamado antes de o mouse mudar a seleção, para gravar o que estava em edição. */
  onLeaveCell: () => boolean;
  onEdit: () => void;
  onFill: (target: Area) => void;
  /** Duplo clique na alça: preenche até o fim dos dados ao lado. */
  onFillDown: () => void;
  onResizeColumns: (cols: number[], width: number | null) => void;
  /** Altura em pontos. `null` volta à automática. */
  onResizeRows: (rows: number[], height: number | null) => void;
  onContextMenu: (point: { x: number; y: number }) => void;
  onZoom: (direction: 1 | -1) => void;
  /** Abre as opções do filtro de uma coluna, embaixo do botão dela. */
  onFilter: (col: number, anchor: DOMRect) => void;
  /** O que fazer com os gráficos. Quem os desenha e arrasta é a própria camada deles. */
  charts: ChartEvents;
  /** Área copiada, com o contorno tracejado. */
  copied: Area | null;
  references: readonly HighlightedReference[];
  problemCells: ReadonlySet<string>;
  /** O campo de digitação, posicionado por quem o cria. */
  editor: (box: { style: CSSProperties; cellWidth: number }) => ReactNode;
  /** Elemento que rola. */
  scrollerRef: RefObject<HTMLDivElement | null>;
}

type Drag =
  | { kind: "cells"; from: Position }
  | { kind: "point"; from: Position }
  | { kind: "lines"; axis: "row" | "col"; from: number }
  | { kind: "fill"; target: Area | null };

/**
 * A planilha na tela: desenha, seleciona e rola. Não conhece o documento nem
 * o que as edições fazem; só avisa o que o usuário pediu.
 */
export function Grid(props: GridProps) {
  const { sheet, cells, metrics, gridlines, selection, onSelect, onPoint, onLeaveCell, copied, references, problemCells, editor, scrollerRef: scroller } = props;
  const { rows, cols } = metrics;
  const [scroll, setScroll] = useState({ top: 0, left: 0, width: 1200, height: 700 });
  const [drag, setDrag] = useState<Drag | null>(null);
  const [resizing, setResizing] = useState<{ axis: "row" | "col"; index: number; start: number; size: number } | null>(null);
  /** Último ponto do mouse ao arrastar, para continuar rolando com ele parado na borda. */
  const pressed = useRef<Drag["kind"] | null>(null);
  const pointer = useRef<{ x: number; y: number } | null>(null);

  useLayoutEffect(() => {
    const element = scroller.current!;
    const observer = new ResizeObserver(() => setScroll((current) => ({ ...current, width: element.clientWidth, height: element.clientHeight })));
    observer.observe(element);
    return () => observer.disconnect();
  }, [scroller]);

  // A área rolável cresce conforme o uso, como no Excel: com um milhão de
  // linhas desde o início, a barra de rolagem não serviria para nada.
  const { head, active, area } = selection;
  const chartBoxes = useMemo(() => sheet.charts.map((chart) => boxOfChart(chart, metrics)), [sheet.charts, metrics]);
  const extent = {
    row: Math.min(Math.max(rows.at(Math.max(0, ...chartBoxes.map(({ top, height }) => top + height))) + 4, cells.used.bottom + 60, rows.at(scroll.top + scroll.height) + 40, active.row + 20, head.row + 20), EXCEL.maxRows),
    col: Math.min(Math.max(cols.at(Math.max(0, ...chartBoxes.map(({ left, width }) => left + width))) + 2, cells.used.right + 12, cols.at(scroll.left + scroll.width) + 8, active.col + 4, head.col + 4), EXCEL.maxColumns),
  };

  // Painéis congelados: as primeiras linhas e colunas, em pixels.
  const frozenRows = fitFrozen(rows, sheet.frozen.rows, (scroll.height - HEADER_HEIGHT) * MAX_FROZEN);
  const frozenCols = fitFrozen(cols, sheet.frozen.cols, (scroll.width - ROW_HEADER_WIDTH) * MAX_FROZEN);
  const frozenHeight = rows.startOf(frozenRows + 1);
  const frozenWidth = cols.startOf(frozenCols + 1);

  const firstRow = Math.max(rows.at(scroll.top + frozenHeight) - OVERSCAN_ROWS, 1);
  const lastRow = Math.min(rows.at(scroll.top + scroll.height) + OVERSCAN_ROWS, EXCEL.maxRows);
  const firstCol = Math.max(cols.at(scroll.left + frozenWidth) - OVERSCAN_COLS, 1);
  const lastCol = Math.min(cols.at(scroll.left + scroll.width) + OVERSCAN_COLS, EXCEL.maxColumns);
  // Só mudam ao passar de uma linha ou coluna: rolar alguns pixels não redesenha as células.
  const view = useMemo((): View => ({ firstRow, lastRow, firstCol, lastCol }), [firstRow, lastRow, firstCol, lastCol]);
  const topView = useMemo((): View => ({ firstRow: 1, lastRow: frozenRows, firstCol, lastCol }), [frozenRows, firstCol, lastCol]);
  const leftView = useMemo((): View => ({ firstRow, lastRow, firstCol: 1, lastCol: frozenCols }), [firstRow, lastRow, frozenCols]);
  const cornerView = useMemo((): View => ({ firstRow: 1, lastRow: frozenRows, firstCol: 1, lastCol: frozenCols }), [frozenRows, frozenCols]);

  // Mantém visível a ponta que o usuário está movendo.
  const wholeColumns = isWholeColumns(area);
  const wholeRows = isWholeRows(area);
  useLayoutEffect(() => {
    const element = scroller.current!;
    const usableWidth = element.clientWidth - ROW_HEADER_WIDTH;
    const usableHeight = element.clientHeight - HEADER_HEIGHT;
    const target = cells.mergeAt(head) ?? { top: head.row, bottom: head.row, left: head.col, right: head.col };
    // O que está congelado já aparece, e o resto não pode ficar por baixo dele.
    if (!wholeColumns && target.top > frozenRows) {
      const top = rows.startOf(target.top) - frozenHeight;
      const bottom = rows.endOf(target.bottom) - usableHeight + 1;
      if (top < element.scrollTop) element.scrollTo({ top });
      else if (bottom > element.scrollTop) element.scrollTo({ top: Math.min(bottom, top) });
    }
    if (!wholeRows && target.left > frozenCols) {
      const left = cols.startOf(target.left) - frozenWidth;
      const right = cols.endOf(target.right) - usableWidth + 1;
      if (left < element.scrollLeft) element.scrollTo({ left });
      else if (right > element.scrollLeft) element.scrollTo({ left: Math.min(right, left) });
    }
    // Só ao mover a seleção: mudar o zoom ou uma largura não deve rolar a tela.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [head.row, head.col, wholeColumns, wholeRows]);

  const { revealed } = props.charts;
  useLayoutEffect(() => {
    const box = chartBoxes[sheet.charts.findIndex(({ id }) => id === revealed)];
    if (!box) return;
    const element = scroller.current!;
    const margin = 20;
    // Se não couber inteiro, o canto de cima, à esquerda, é o que deve aparecer.
    const place = (start: number, size: number, current: number, visible: number, frozen: number) =>
      Math.max(Math.min(Math.max(current, start + size + margin - visible), start - margin - frozen), 0);
    element.scrollTo({
      top: place(box.top, box.height, element.scrollTop, element.clientHeight - HEADER_HEIGHT, frozenHeight),
      left: place(box.left, box.width, element.scrollLeft, element.clientWidth - ROW_HEADER_WIDTH, frozenWidth),
    });
    // Só quando ele é criado: arrastá-lo depois não deve rolar a tela.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [revealed]);

  const positionAt = (x: number, y: number): Position => {
    const element = scroller.current!;
    const box = element.getBoundingClientRect();
    const top = Math.max(y - box.top - HEADER_HEIGHT, 0);
    const left = Math.max(x - box.left - ROW_HEADER_WIDTH, 0);
    return clampPosition({
      row: rows.at(top < frozenHeight ? top : top + element.scrollTop),
      col: cols.at(left < frozenWidth ? left : left + element.scrollLeft),
    });
  };

  /** Área citada ao arrastar durante uma fórmula. Dentro da mesma mesclagem, continua uma célula só. */
  const pointedArea = (from: Position, to: Position): Area => {
    const merge = cells.mergeAt(from);
    const inside = merge && to.row >= merge.top && to.row <= merge.bottom && to.col >= merge.left && to.col <= merge.right;
    return selectRange(from, inside ? from : to).area;
  };

  const extend = (current: Drag, position: Position) => {
    switch (current.kind) {
      case "cells":
        return onSelect(selectRange(current.from, position));
      case "point":
        return void onPoint(pointedArea(current.from, position), false);
      case "lines":
        return onSelect(selectLines(current.axis, current.from, position[current.axis]));
      case "fill":
        return setDrag({ kind: "fill", target: fillTarget(area, position) });
    }
  };

  const onPointerDown = (event: ReactPointerEvent) => {
    if (event.button === 1) return;
    const target = event.target as HTMLElement;
    if (target.closest("textarea, .column-resizer, .row-resizer, .filter-button, .list-button")) return;
    // O padrão tiraria o foco do campo de digitação antes de gravarmos o texto.
    event.preventDefault();
    const element = scroller.current!;
    // Clicar na barra de rolagem não é clicar em uma célula.
    const box = element.getBoundingClientRect();
    if (event.clientX > box.left + element.clientWidth || event.clientY > box.top + element.clientHeight) return;

    const position = positionAt(event.clientX, event.clientY);
    const inHeader = event.clientY < box.top + HEADER_HEIGHT;
    const inRowHeader = event.clientX < box.left + ROW_HEADER_WIDTH;
    const begin = (next: Drag) => {
      element.setPointerCapture(event.pointerId);
      pressed.current = next.kind;
      setDrag(next);
    };

    if (event.button === 2) {
      // O menu age sobre a seleção; só muda se o clique for fora dela.
      const inside = inHeader
        ? wholeColumns && position.col >= area.left && position.col <= area.right
        : inRowHeader
          ? wholeRows && position.row >= area.top && position.row <= area.bottom
          : position.row >= area.top && position.row <= area.bottom && position.col >= area.left && position.col <= area.right;
      if (!onLeaveCell()) return;
      if (!inside) onSelect(inHeader ? selectLines("col", position.col, position.col) : inRowHeader ? selectLines("row", position.row, position.row) : selectCell(position));
      return;
    }
    if (target.closest(".fill-handle")) return begin({ kind: "fill", target: null });

    if (inHeader || inRowHeader) {
      if (inHeader && inRowHeader) {
        if (onLeaveCell()) onSelect({ active: { row: 1, col: 1 }, head: { row: 1, col: 1 }, area: { top: 1, left: 1, bottom: EXCEL.maxRows, right: EXCEL.maxColumns } });
        return;
      }
      if (!onLeaveCell()) return;
      const axis = inHeader ? "col" : "row";
      const from = event.shiftKey ? active[axis] : position[axis];
      onSelect(selectLines(axis, from, position[axis]));
      return begin({ kind: "lines", axis, from });
    }

    // Em uma fórmula, uma área mesclada é citada pela primeira célula, que tem o valor.
    const merge = cells.mergeAt(position);
    const pointed = merge ? { row: merge.top, col: merge.left } : position;
    if (onPoint(selectCell(pointed).area, true)) return begin({ kind: "point", from: pointed });
    if (!onLeaveCell()) return;
    const from = event.shiftKey ? active : position;
    onSelect(selectRange(from, position));
    begin({ kind: "cells", from });
  };

  const onPointerMove = (event: ReactPointerEvent) => {
    if (!drag) return;
    pointer.current = { x: event.clientX, y: event.clientY };
    extend(drag, positionAt(event.clientX, event.clientY));
  };

  const onPointerUp = () => {
    if (drag?.kind === "fill" && drag.target) props.onFill(drag.target);
    setDrag(null);
    pointer.current = null;
  };

  // Arrastar para fora da grade continua rolando enquanto o botão estiver apertado.
  const scrollWhileDragging = useEffectEvent(() => {
    const point = pointer.current;
    if (!drag || !point) return;
    const element = scroller.current!;
    const box = element.getBoundingClientRect();
    const speed = (value: number, low: number, high: number) => (value < low ? value - low : value > high ? value - high : 0);
    const x = drag.kind === "lines" && drag.axis === "row" ? 0 : speed(point.x, box.left + ROW_HEADER_WIDTH, box.left + element.clientWidth);
    const y = drag.kind === "lines" && drag.axis === "col" ? 0 : speed(point.y, box.top + HEADER_HEIGHT, box.top + element.clientHeight);
    if (x === 0 && y === 0) return;
    element.scrollBy(Math.sign(x) * Math.min(Math.abs(x), 60), Math.sign(y) * Math.min(Math.abs(y), 60));
    extend(drag, positionAt(point.x, point.y));
  });
  const dragging = drag !== null;
  useEffect(() => {
    if (!dragging) return;
    const timer = setInterval(scrollWhileDragging, 50);
    return () => clearInterval(timer);
  }, [dragging]);

  const onWheel = useEffectEvent((event: WheelEvent) => {
    if (!event.ctrlKey) return;
    event.preventDefault();
    props.onZoom(event.deltaY < 0 ? 1 : -1);
  });
  useEffect(() => {
    // O React registra a roda como passiva, e assim não dá para impedir o zoom da página.
    const element = scroller.current!;
    const listener = (event: WheelEvent) => onWheel(event);
    element.addEventListener("wheel", listener, { passive: false });
    return () => element.removeEventListener("wheel", listener);
  }, [scroller]);

  /** Retângulo de uma área, cortado perto da parte visível. */
  const boxOf = ({ top, left, bottom, right }: Area, view: View): CSSProperties => {
    const firstRow = Math.max(top, view.firstRow - 1);
    const lastRow = Math.min(bottom, view.lastRow + 1);
    const firstCol = Math.max(left, view.firstCol - 1);
    const lastCol = Math.min(right, view.lastCol + 1);
    if (firstRow > lastRow || firstCol > lastCol) return { display: "none" };
    const x = cols.startOf(firstCol);
    const y = rows.startOf(firstRow);
    return { left: x - 1, top: y - 1, width: cols.endOf(lastCol) - x + 1, height: rows.endOf(lastRow) - y + 1 };
  };

  const headerClass = (selected: boolean, whole: boolean, ...others: (string | false)[]) => [selected && (whole ? "whole" : "active"), ...others].filter(Boolean).join(" ");
  const { filter } = sheet;
  const isFiltering = filter !== null && filter.columns.length > 0;
  const { bottom: activeBottom, right: activeRight } = cells.mergeAt(active) ?? { bottom: active.row, right: active.col };
  const activeBox = {
    left: cols.startOf(active.col) - 1,
    top: rows.startOf(active.row) - 1,
    width: cols.endOf(activeRight) - cols.startOf(active.col) + 1,
    height: rows.endOf(activeBottom) - rows.startOf(active.row) + 1,
  };

  /** Borda que se arrasta no cabeçalho para mudar a largura ou a altura. */
  const resizer = (axis: "row" | "col", index: number) => {
    const sizes = axis === "col" ? cols : rows;
    const pointOf = (event: ReactPointerEvent) => (axis === "col" ? event.clientX : event.clientY);
    const sizeAt = (event: ReactPointerEvent) => (resizing ? Math.max(resizing.size + pointOf(event) - resizing.start, axis === "col" ? 12 : 8) : 0);
    const resize = (size: number | null) => {
      if (axis === "col") props.onResizeColumns(selectedLines(area, "col", index), size === null ? null : pixelsToWidth(size / metrics.zoom));
      else props.onResizeRows(selectedLines(area, "row", index), size === null ? null : pixelsToPoints(size / metrics.zoom));
    };
    return (
      <span
        className={axis === "col" ? "column-resizer" : "row-resizer"}
        onPointerDown={(event) => {
          event.preventDefault();
          event.stopPropagation();
          event.currentTarget.setPointerCapture(event.pointerId);
          setResizing({ axis, index, start: pointOf(event), size: sizes.sizeOf(index) });
        }}
        onPointerMove={(event) => {
          if (!resizing) return;
          // Mostra a guia sem mexer no documento, que só muda ao soltar.
          const guide = scroller.current!.querySelector<HTMLElement>(".resize-guide");
          if (guide) guide.style[axis === "col" ? "left" : "top"] = `${guideStart(axis, index) + sizeAt(event)}px`;
        }}
        onPointerUp={(event) => {
          const size = sizeAt(event);
          setResizing(null);
          if (resizing && Math.abs(size - resizing.size) >= 2) resize(size);
        }}
        onDoubleClick={(event) => {
          event.stopPropagation();
          resize(null);
        }}
      />
    );
  };
  /** Onde a linha ou coluna começa na tela. O que está congelado acompanha a rolagem. */
  const guideStart = (axis: "row" | "col", index: number) =>
    axis === "col"
      ? ROW_HEADER_WIDTH + cols.startOf(index) + (index <= frozenCols ? scroll.left : 0)
      : HEADER_HEIGHT + rows.startOf(index) + (index <= frozenRows ? scroll.top : 0);

  const columnHeaders = (from: number, to: number, offset: number) =>
    cols.shown(from, to).map((col) => (
      <div
        key={col}
        role="columnheader"
        aria-colindex={col}
        className={headerClass(col >= area.left && col <= area.right, wholeColumns, cells.hiddenColumns.has(col + 1) && "before-hidden")}
        style={{ left: offset + cols.startOf(col), width: cols.sizeOf(col), height: HEADER_HEIGHT }}
      >
        {columnLetter(col)}
        {resizer("col", col)}
      </div>
    ));
  const rowHeaders = (from: number, to: number) =>
    rows.shown(from, to).map((row) => (
      <div
        key={row}
        role="rowheader"
        className={headerClass(row >= area.top && row <= area.bottom, wholeRows, cells.hiddenRows.has(row + 1) && "before-hidden", isFiltering && row > filter.area.top && row <= filter.area.bottom && "filtered")}
        style={{ top: rows.startOf(row), height: rows.sizeOf(row), lineHeight: `${Math.min(rows.sizeOf(row), rows.sizeOf(EXCEL.maxRows)) - 1}px` }}
      >
        <span>{row}</span>
        {resizer("row", row)}
      </div>
    ));

  /** Os botões do filtro, no canto dos títulos. */
  const filterButtons = ({ top, left, right }: Area, view: View) =>
    cols.shown(Math.max(left, view.firstCol), Math.min(right, view.lastCol)).map((col) => {
      const isOn = filter!.columns.some(({ index }) => index === col - left);
      return (
        <button
          key={col}
          type="button"
          tabIndex={-1}
          className={isOn ? "filter-button on" : "filter-button"}
          aria-label={`Filtrar a coluna ${columnLetter(col)}`}
          title={isOn ? "Coluna filtrada" : "Filtrar"}
          style={{ left: Math.max(cols.endOf(col) - 19, cols.startOf(col)), top: Math.max(rows.endOf(top) - 19, rows.startOf(top)) }}
          onPointerDown={(event) => event.preventDefault()}
          onDoubleClick={(event) => event.stopPropagation()}
          onClick={(event) => props.onFilter(col, event.currentTarget.getBoundingClientRect())}
        >
          <Icon name={isOn ? "filterSmall" : "chevronDownSmall"} />
        </button>
      );
    });

  /** As células e o que se desenha sobre elas, na parte da planilha que um painel mostra. */
  const layers = (view: View, isInPane: (corner: Position) => boolean) => {
    const box = boxOf(area, view);
    return (
      <>
        <CellLayer cells={cells} metrics={metrics} view={view} gridlines={gridlines} problemCells={problemCells} />
        <div className="selection-fill" style={box}>
          {/* A sombra cobre a seleção inteira e deixa a célula ativa clara. */}
          <div style={{ ...activeBox, left: activeBox.left - Number(box.left), top: activeBox.top - Number(box.top) }} />
        </div>
        <div className="selection-border" style={box} />
        {references.map(({ area: referenced, color }, index) => (
          <div key={index} className="reference" style={{ ...boxOf(referenced, view), color }} />
        ))}
        {copied && (
          <svg className="copied" style={boxOf(copied, view)} aria-hidden="true">
            <rect width="100%" height="100%" />
          </svg>
        )}
        {filter && filter.area.top >= view.firstRow && filter.area.top <= view.lastRow && rows.sizeOf(filter.area.top) > 0 && filterButtons(filter.area, view)}
        {drag?.kind === "fill" && drag.target && <div className="fill-preview" style={boxOf(drag.target, view)} />}
        <ChartLayer
          charts={sheet.charts}
          metrics={metrics}
          visible={{ left: cols.startOf(view.firstCol), top: rows.startOf(view.firstRow), right: cols.endOf(view.lastCol), bottom: rows.endOf(view.lastRow) }}
          events={props.charts}
        />
        {!props.charts.selected && !wholeColumns && !wholeRows && area.bottom <= view.lastRow && area.right <= view.lastCol && isInPane({ row: area.bottom, col: area.right }) && (
          <div className="fill-handle" style={{ left: cols.endOf(area.right) - 4, top: rows.endOf(area.bottom) - 4 }} />
        )}
      </>
    );
  };

  // O campo de digitação é um só, para nunca perder o foco. Em uma célula
  // congelada ele acompanha a rolagem e fica acima do painel dela.
  const isTopFrozen = active.row <= frozenRows;
  const isLeftFrozen = active.col <= frozenCols;
  const editorLayer = isTopFrozen && isLeftFrozen ? 5 : isTopFrozen || isLeftFrozen ? 3 : 1;
  const sheetHeight = rows.endOf(extent.row);
  const sheetWidth = cols.endOf(extent.col);

  return (
    <div
      className={`grid${drag?.kind === "fill" ? " filling" : ""}${props.charts.selected ? " with-chart" : ""}`}
      ref={scroller}
      role="grid"
      aria-label={`Aba ${sheet.name}`}
      aria-rowcount={EXCEL.maxRows}
      aria-colcount={EXCEL.maxColumns}
      aria-multiselectable="true"
      onScroll={({ currentTarget: { scrollTop: top, scrollLeft: left } }) => setScroll((current) => ({ ...current, top, left }))}
      onPointerDown={onPointerDown}
      onPointerMove={onPointerMove}
      onPointerUp={onPointerUp}
      onPointerCancel={onPointerUp}
      onDoubleClick={(event) => {
        // Com o mouse capturado, o alvo do evento é sempre a grade; vale onde o clique começou.
        if (pressed.current === "fill") props.onFillDown();
        else if (pressed.current === "cells" && !(event.target instanceof HTMLTextAreaElement)) props.onEdit();
      }}
      onContextMenu={(event) => {
        event.preventDefault();
        props.onContextMenu({ x: event.clientX, y: event.clientY });
      }}
    >
      <div className="sheet" style={{ width: ROW_HEADER_WIDTH + sheetWidth, height: HEADER_HEIGHT + sheetHeight }}>
        <div className="column-headers" role="row" style={{ height: HEADER_HEIGHT }}>
          <div className="corner" style={{ width: ROW_HEADER_WIDTH, height: HEADER_HEIGHT }} title="Selecionar tudo" />
          {columnHeaders(Math.max(firstCol, frozenCols + 1), lastCol, ROW_HEADER_WIDTH)}
          {frozenCols > 0 && (
            <div className="frozen-headers cols" style={{ left: ROW_HEADER_WIDTH, marginLeft: ROW_HEADER_WIDTH, marginTop: -HEADER_HEIGHT, width: frozenWidth, height: HEADER_HEIGHT }}>
              {columnHeaders(1, frozenCols, 0)}
            </div>
          )}
        </div>
        <div className="row-headers" style={{ width: ROW_HEADER_WIDTH, height: sheetHeight }}>
          {rowHeaders(Math.max(firstRow, frozenRows + 1), lastRow)}
          {frozenRows > 0 && (
            <div className="frozen-headers rows" style={{ top: HEADER_HEIGHT, width: ROW_HEADER_WIDTH, height: frozenHeight }}>
              {rowHeaders(1, frozenRows)}
            </div>
          )}
        </div>
        {resizing && (
          <div
            className={`resize-guide ${resizing.axis}`}
            style={
              resizing.axis === "col"
                ? { left: guideStart("col", resizing.index) + resizing.size, top: 0, height: HEADER_HEIGHT + sheetHeight }
                : { top: guideStart("row", resizing.index) + resizing.size, left: 0, width: ROW_HEADER_WIDTH + sheetWidth }
            }
          />
        )}
        <div className="cells" style={{ left: ROW_HEADER_WIDTH, top: HEADER_HEIGHT }}>
          {layers(view, ({ row, col }) => row > frozenRows && col > frozenCols)}
        </div>
        {frozenRows > 0 && (
          <div className="frozen-track" style={{ zIndex: 2 }}>
            <div className="frozen top" style={{ top: HEADER_HEIGHT, marginTop: HEADER_HEIGHT, marginLeft: ROW_HEADER_WIDTH, height: frozenHeight }}>
              {layers(topView, ({ row, col }) => row <= frozenRows && col > frozenCols)}
            </div>
          </div>
        )}
        {frozenCols > 0 && (
          <div className="frozen-track" style={{ zIndex: 2 }}>
            <div className="frozen left" style={{ left: ROW_HEADER_WIDTH, marginTop: HEADER_HEIGHT, marginLeft: ROW_HEADER_WIDTH, width: frozenWidth, height: sheetHeight }}>
              {layers(leftView, ({ row, col }) => row > frozenRows && col <= frozenCols)}
            </div>
          </div>
        )}
        {frozenRows > 0 && frozenCols > 0 && (
          <div className="frozen-track" style={{ zIndex: 4 }}>
            <div
              className="frozen top left"
              style={{ top: HEADER_HEIGHT, left: ROW_HEADER_WIDTH, marginTop: HEADER_HEIGHT, marginLeft: ROW_HEADER_WIDTH, width: frozenWidth, height: frozenHeight }}
            >
              {layers(cornerView, ({ row, col }) => row <= frozenRows && col <= frozenCols)}
            </div>
          </div>
        )}
        <div
          className="editor-layer"
          style={{ zIndex: editorLayer, left: ROW_HEADER_WIDTH + (isLeftFrozen ? scroll.left : 0), top: HEADER_HEIGHT + (isTopFrozen ? scroll.top : 0) }}
        >
          {editor({ style: activeBox, cellWidth: activeBox.width - 1 })}
        </div>
      </div>
    </div>
  );
}

const range = (from: number, to: number) => Array.from({ length: Math.max(to - from + 1, 0) }, (_, index) => from + index);

/** Quantas das linhas ou colunas congeladas cabem na tela, em uma janela pequena. */
function fitFrozen(axis: Axis, count: number, available: number): number {
  if (count === 0 || axis.startOf(count + 1) <= available) return count;
  return Math.max(axis.at(Math.max(available, 0)) - 1, 0);
}

/** Ao redimensionar uma linha ou coluna que faz parte de várias selecionadas, todas mudam. */
function selectedLines(area: Area, axis: "row" | "col", index: number): number[] {
  const [from, to] = axis === "col" ? [area.left, area.right] : [area.top, area.bottom];
  const isWhole = axis === "col" ? isWholeColumns(area) && !isWholeRows(area) : isWholeRows(area) && !isWholeColumns(area);
  return isWhole && index >= from && index <= to ? range(from, to) : [index];
}

/** Área a preencher: a alça anda só na vertical ou só na horizontal. */
function fillTarget(source: Area, { row, col }: Position): Area | null {
  const down = row - source.bottom;
  const up = source.top - row;
  const right = col - source.right;
  const left = source.left - col;
  const farthest = Math.max(down, up, right, left);
  if (farthest <= 0) return null;
  if (farthest === down) return { ...source, top: source.bottom + 1, bottom: row };
  if (farthest === up) return { ...source, top: row, bottom: source.top - 1 };
  if (farthest === right) return { ...source, left: source.right + 1, right: col };
  return { ...source, left: col, right: source.left - 1 };
}
