import { Dismiss16Regular } from "@fluentui/react-icons";
import { formatAddress, type Position } from "@xlsx-copilot/core";
import type { ImportReport } from "./useProject.ts";

interface ImportPanelProps {
  report: ImportReport;
  sheetNames: readonly string[];
  onSelect: (location: { sheet: number; cell: Position }) => void;
  onClose: () => void;
}

/** Quantos endereços mostrar em cada linha. O total está no texto. */
const SHOWN_CELLS = 5;

/** O que a planilha original tinha e não veio, com atalhos para as células afetadas. */
export function ImportPanel({ report, sheetNames, onSelect, onClose }: ImportPanelProps) {
  return (
    <section className="problems import-report" aria-label="Diferenças em relação ao original">
      <header>
        <h2>O que mudou em relação a {report.name}</h2>
        <button type="button" className="icon-button" aria-label="Fechar" onClick={onClose}>
          <Dismiss16Regular />
        </button>
      </header>
      <ul>
        {report.losses.map(({ code, message, cells, count }) => (
          <li key={code}>
            {message}{" "}
            {cells.slice(0, SHOWN_CELLS).map((cell) => (
              <button type="button" key={`${cell.sheet} ${formatAddress(cell)}`} onClick={() => onSelect({ sheet: cell.sheet, cell })}>
                {/* A aba pode ter sido excluída desde a abertura. */}
                {sheetNames.length > 1 && `${sheetNames[cell.sheet] ?? "?"}!`}
                {formatAddress(cell)}
              </button>
            ))}
            {cells.length > 0 && count > SHOWN_CELLS && "…"}
          </li>
        ))}
      </ul>
    </section>
  );
}
