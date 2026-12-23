import type { CompiledChart } from "@xlsx-copilot/core";
import { useState, type PointerEvent } from "react";
import type { Metrics } from "../grid/metrics.ts";
import { ChartView } from "./ChartView.tsx";
import { boxOfChart, HANDLES, moveBox, placeOfBox, resizeBox, type Box, type Handle, type Place } from "./place.ts";

/** Menos que isto é um clique com a mão tremida, e não um arrasto. */
const DRAG_START = 3;

export interface ChartEvents {
  selected: string | null;
  /** Um gráfico recém-criado, que precisa aparecer na tela. */
  revealed: string | null;
  /** Falso se o clique não puder selecionar, como durante uma fórmula com erro. */
  onSelect: (id: string) => boolean;
  onPlace: (id: string, place: Place) => void;
  onOpen: (id: string) => void;
}

interface ChartLayerProps {
  charts: readonly CompiledChart[];
  metrics: Metrics;
  /** Parte da planilha que está na tela. Os gráficos fora dela não são desenhados. */
  visible: { left: number; top: number; right: number; bottom: number };
  /** Sem eles, os gráficos só aparecem. */
  events?: ChartEvents;
}

/** Os gráficos sobre a planilha, que se movem e mudam de tamanho com o mouse. */
export function ChartLayer({ charts, metrics, visible, events }: ChartLayerProps) {
  const [drag, setDrag] = useState<{ id: string; handle: Handle | null; x: number; y: number; from: Box; box: Box; moved: boolean } | null>(null);

  const begin = (event: PointerEvent, chart: CompiledChart, handle: Handle | null) => {
    if (!events || event.button === 1) return;
    // O foco continua na planilha, que recebe as teclas também para o gráfico.
    event.preventDefault();
    event.stopPropagation();
    if (!events.onSelect(chart.id) || event.button !== 0) return;
    event.currentTarget.setPointerCapture(event.pointerId);
    const box = boxOfChart(chart, metrics);
    setDrag({ id: chart.id, handle, x: event.clientX, y: event.clientY, from: box, box, moved: false });
  };
  const move = (event: PointerEvent) => {
    if (!drag) return;
    const x = event.clientX - drag.x;
    const y = event.clientY - drag.y;
    if (!drag.moved && Math.hypot(x, y) < DRAG_START) return;
    setDrag({ ...drag, moved: true, box: drag.handle ? resizeBox(drag.from, drag.handle, x, y, metrics.zoom, event.shiftKey) : moveBox(drag.from, x, y) });
  };
  const end = () => {
    // Só ao soltar o documento muda, para o gesto ser um passo só do desfazer.
    if (drag?.moved) events?.onPlace(drag.id, placeOfBox(drag.box, metrics));
    setDrag(null);
  };

  return charts.map((chart) => {
    const isDragged = drag?.id === chart.id && drag.moved;
    const box = isDragged ? drag.box : boxOfChart(chart, metrics);
    const isVisible = box.left < visible.right && box.left + box.width > visible.left && box.top < visible.bottom && box.top + box.height > visible.top;
    if (!isVisible && !isDragged) return null;
    const isSelected = events?.selected === chart.id;
    const resized = isDragged && drag.handle ? { ...chart, width: box.width / metrics.zoom, height: box.height / metrics.zoom } : chart;
    return (
      <div
        key={chart.id}
        className={`chart${isSelected ? " selected" : ""}${isDragged ? " dragging" : ""}`}
        style={box}
        onPointerDown={(event) => begin(event, chart, null)}
        onPointerMove={move}
        onPointerUp={end}
        onPointerCancel={() => setDrag(null)}
        onDoubleClick={(event) => {
          event.stopPropagation();
          events?.onOpen(chart.id);
        }}
      >
        <ChartView chart={resized} zoom={metrics.zoom} hasTips={events !== undefined && drag === null} />
        {isSelected && HANDLES.map((handle) => <span key={handle} className={`chart-handle ${handle}`} onPointerDown={(event) => begin(event, chart, handle)} />)}
      </div>
    );
  });
}
