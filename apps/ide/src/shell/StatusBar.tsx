import { momentParts, totalFormat, type CompiledCell } from "@xlsx-copilot/core";
import { useMemo } from "react";
import { Icon } from "../icons/Icon.tsx";
import { displayValue } from "../grid/display.ts";

export const ZOOM = { min: 0.5, max: 2, step: 0.1 };

interface StatusBarProps {
  mode: string;
  notice: string | null;
  /** Células selecionadas, para os totais. */
  cells: readonly CompiledCell[];
  problems: number;
  onShowProblems: () => void;
  zoom: number;
  onZoom: (zoom: number) => void;
  /** Devolve o teclado à planilha. */
  onLeave: () => void;
}

/** Rodapé: o que está acontecendo, os totais da seleção e o zoom. */
export function StatusBar({ mode, notice, cells, problems, onShowProblems, zoom, onZoom, onLeave }: StatusBarProps) {
  const totals = useMemo(() => summarize(cells), [cells]);
  return (
    <footer className="status-bar" onClick={onLeave}>
      <span role="status">{notice ?? mode}</span>
      {problems > 0 && (
        <button type="button" className="problem-count" onClick={onShowProblems}>
          <Icon name="warning" />
          {problems === 1 ? "1 problema" : `${problems} problemas`}
        </button>
      )}
      <dl className="totals">
        {totals.map(([name, value]) => (
          <div key={name}>
            <dt>{name}:</dt> <dd>{value}</dd>
          </div>
        ))}
      </dl>
      <div className="zoom">
        <button type="button" className="icon-button" aria-label="Diminuir zoom" onClick={() => onZoom(zoom - ZOOM.step)}>
          <Icon name="subtract" />
        </button>
        <input type="range" aria-label="Zoom" min={ZOOM.min} max={ZOOM.max} step={ZOOM.step} value={zoom} onChange={(event) => onZoom(Number(event.target.value))} />
        <button type="button" className="icon-button" aria-label="Aumentar zoom" onClick={() => onZoom(zoom + ZOOM.step)}>
          <Icon name="add" />
        </button>
        <button type="button" className="zoom-value" title="Voltar a 100%" onClick={() => onZoom(1)}>
          {Math.round(zoom * 100)}%
        </button>
      </div>
    </footer>
  );
}

function summarize(cells: readonly CompiledCell[]): [string, string][] {
  const filled = cells.filter(({ value }) => value !== null);
  if (filled.length < 2) return [];
  const count: [string, string] = ["Contagem", String(filled.length)];
  const numbers = filled.filter((cell) => typeof cell.value === "number");
  if (numbers.length === 0) return [count];
  const sum = numbers.reduce((total, { value }) => total + (value as number), 0);
  // O formato da primeira célula vale para o resultado, como no Excel. Somar datas não faz sentido.
  const { format } = numbers[0]!;
  const average: [string, string] = ["Média", displayValue(sum / numbers.length, format)];
  return momentParts(format)?.date ? [average, count] : [average, count, ["Soma", displayValue(sum, format && totalFormat(format))]];
}
