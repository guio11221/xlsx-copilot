import { Dismiss16Regular } from "@fluentui/react-icons";
import { formatAddress, type Problem } from "@xlsx-copilot/core";
import type { ProblemLocation } from "./locate.ts";

/** Um problema e o lugar em que ele está. */
export interface LocatedProblem extends Problem {
  location: ProblemLocation;
}

interface ProblemPanelProps {
  problems: readonly LocatedProblem[];
  truncated: boolean;
  sheetNames: readonly string[];
  onSelect: (location: ProblemLocation) => void;
  onClose: () => void;
}

/** Lista de problemas de todas as abas. Clicar em um leva até ele. */
export function ProblemPanel({ problems, truncated, sheetNames, onSelect, onClose }: ProblemPanelProps) {
  if (problems.length === 0) return null;
  const place = ({ sheet, cell }: ProblemLocation) => {
    const name = sheetNames.length > 1 || !cell ? (sheetNames[sheet] ?? "") : "";
    return [name, cell && formatAddress(cell)].filter(Boolean).join(" ");
  };
  return (
    <section className="problems" aria-label="Problemas">
      <header>
        <h2>{problems.length === 1 ? "1 problema" : `${problems.length}${truncated ? "+" : ""} problemas`}</h2>
        <button type="button" className="icon-button" aria-label="Fechar" onClick={onClose}>
          <Dismiss16Regular />
        </button>
      </header>
      <ul>
        {problems.map(({ path, code, message, location }) => (
          <li key={`${path} ${code} ${message}`}>
            <button type="button" onClick={() => onSelect(location)}>
              <span className="address">{place(location)}</span> {message}
            </button>
          </li>
        ))}
      </ul>
    </section>
  );
}
