import type { CompiledChart } from "@xlsx-copilot/core";
import { memo, useMemo, useState } from "react";
import { measureText } from "../grid/measure.ts";
import { createPlot, type PlotShape } from "./plot.ts";

const FONT = 'Calibri, Carlito, "Segoe UI", sans-serif';
const TIP_WIDTH = 220;

const measure = (text: string, size: number, bold?: boolean) => measureText(text, `${bold ? "600 " : ""}${size}px ${FONT}`);

interface ChartViewProps {
  chart: CompiledChart;
  zoom: number;
  /** Mostra os valores sob o mouse. */
  hasTips: boolean;
}

/** Desenha um gráfico do tamanho escolhido nele. */
export const ChartView = memo(function ChartView({ chart, zoom, hasTips }: ChartViewProps) {
  const { width, height } = chart;
  const plot = useMemo(() => createPlot(chart, measure), [chart]);
  const [pointer, setPointer] = useState<{ x: number; y: number } | null>(null);
  const tip = hasTips && pointer ? plot.tipAt(pointer.x, pointer.y) : null;
  // A dica fica do lado que tiver espaço, para não cobrir o que se aponta.
  const isLeft = tip !== null && tip.x > width / 2;

  return (
    <>
      <svg
        viewBox={`0 0 ${width} ${height}`}
        width={width * zoom}
        height={height * zoom}
        role="img"
        aria-label={chart.title ?? "Gráfico sem título"}
        fontFamily={FONT}
        onPointerMove={(event) => {
          const box = event.currentTarget.getBoundingClientRect();
          setPointer({ x: (event.clientX - box.left) / zoom, y: (event.clientY - box.top) / zoom });
        }}
        onPointerLeave={() => setPointer(null)}
      >
        {plot.shapes.map((shape, index) => (
          <Shape key={index} {...shape} />
        ))}
        {tip && <Shape {...tip.highlight} />}
        {plot.texts.map(({ x, y, text, size, color, anchor, bold, vertical }, index) => (
          <text key={index} x={x} y={y} fontSize={size} fill={color} textAnchor={anchor} fontWeight={bold ? 600 : undefined} transform={vertical ? `rotate(-90 ${x} ${y})` : undefined}>
            {text}
          </text>
        ))}
      </svg>
      {tip && (
        <div className="chart-tip" style={{ top: tip.y * zoom, maxWidth: TIP_WIDTH, ...(isLeft ? { right: (width - tip.x) * zoom + 12 } : { left: tip.x * zoom + 12 }) }}>
          <strong>{tip.title}</strong>
          {tip.rows.slice(0, 12).map(({ name, value, color }, index) => (
            <span key={index}>
              <i style={{ background: color }} />
              <span>{name}</span>
              <b>{value}</b>
            </span>
          ))}
        </div>
      )}
    </>
  );
});

function Shape({ d, fill = "none", stroke, width, opacity }: PlotShape) {
  return <path d={d} fill={fill} stroke={stroke} strokeWidth={width} opacity={opacity} strokeLinejoin="round" strokeLinecap="round" />;
}
