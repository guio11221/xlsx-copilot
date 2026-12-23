import type { ConversionReport } from "@xlsx-copilot/converter";
import { Icon } from "../icons/Icon.tsx";
import type { ConversionItem, ConversionState } from "./useConversions.ts";

interface ConvertPageProps {
  items: readonly ConversionItem[];
  onChoose: () => void;
  onClear: () => void;
}

/** Quantos endereços mostrar em cada linha. O total está no texto. */
const SHOWN_CELLS = 6;

/** Converte vários arquivos de uma vez e mostra o que mudou em cada um. */
export function ConvertPage({ items, onChoose, onClear }: ConvertPageProps) {
  const finished = items.filter(({ state }) => state.status === "done" || state.status === "failed").length;
  return (
    <section className="convert" aria-labelledby="convert-title">
      <header>
        <h2 id="convert-title">Converter para .xlsx</h2>
        {finished > 0 && (
          <button type="button" className="plain link" onClick={onClear}>
            Limpar lista
          </button>
        )}
      </header>
      <p>Aceita .xls, .xlsb, .xlsm, .csv, texto e tabelas em HTML. O .xlsx é criado na mesma pasta, e o original não muda.</p>
      <button type="button" className="choose" onClick={onChoose}>
        <Icon name="open" />
        Escolher arquivos
      </button>
      {items.length > 0 && (
        <>
          <p role="status">{finished < items.length ? `${finished} de ${items.length} prontos` : summarize(items)}</p>
          <ul>
            {items.map(({ id, fileName, folder, state }) => (
              <li key={id}>
                <span className={`convert-mark ${state.status}`}>{state.status === "done" ? <Icon name="check" /> : state.status === "failed" ? <Icon name="close" /> : null}</span>
                <div>
                  <p className="convert-name" title={`${folder}\\${fileName}`}>
                    {fileName}
                    {state.status === "done" && <> → {state.fileName}</>}
                  </p>
                  <p className="convert-result">{describe(state)}</p>
                  {state.status === "done" && <Differences report={state.report} />}
                </div>
                {state.status === "done" && (
                  <button type="button" onClick={() => window.desktop.showConversion(id)}>
                    Mostrar na pasta
                  </button>
                )}
              </li>
            ))}
          </ul>
        </>
      )}
    </section>
  );
}

function Differences({ report: { differences, sheets } }: { report: ConversionReport }) {
  if (differences.length === 0) return null;
  return (
    <ul>
      {differences.map(({ code, message, cells, count }) => (
        <li key={code}>
          {message}
          {cells.length > 0 && (
            <span>
              {" "}
              {cells.slice(0, SHOWN_CELLS).map(({ sheet, cell }) => (sheets.length > 1 ? `${sheet}!${cell}` : cell)).join(", ")}
              {count > SHOWN_CELLS && "…"}
            </span>
          )}
        </li>
      ))}
    </ul>
  );
}

function describe(state: ConversionState): string {
  switch (state.status) {
    case "waiting":
      return "Na fila";
    case "running":
      return "Convertendo…";
    case "failed":
      return state.message;
    case "done": {
      const { cells, formulas, differences } = state.report;
      return `${count(cells, "célula")}, ${count(formulas, "fórmula")}${differences.length === 0 ? ". Nenhuma diferença encontrada." : ""}`;
    }
  }
}

function summarize(items: readonly ConversionItem[]): string {
  const done = items.flatMap(({ state }) => (state.status === "done" ? [state] : []));
  const changed = done.filter(({ report }) => report.differences.length > 0).length;
  const failed = items.length - done.length;
  return [
    done.length === 1 ? "1 arquivo convertido" : `${done.length} arquivos convertidos`,
    changed > 0 && `${changed} com diferenças`,
    failed > 0 && (failed === 1 ? "1 não pôde ser convertido" : `${failed} não puderam ser convertidos`),
  ]
    .filter(Boolean)
    .join(", ");
}

const count = (value: number, name: string): string => `${value.toLocaleString("pt-BR")} ${name}${value === 1 ? "" : "s"}`;
