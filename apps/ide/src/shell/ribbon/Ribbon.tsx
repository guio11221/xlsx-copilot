import { useEffect, useRef, useState } from "react";
import type { ChartActions } from "../../chart/chart-actions.ts";
import type { SheetActions } from "../../sheet-actions.ts";
import type { Tools, ViewState } from "../tools.ts";
import { ChartTab } from "./ChartTab.tsx";
import { HomeTab } from "./HomeTab.tsx";
import { DataTab, FormulasTab, InsertTab, TableTab, ViewTab } from "./tabs.tsx";

const TABS = { home: "Página Inicial", insert: "Inserir", formulas: "Fórmulas", data: "Dados", view: "Exibir", table: "Tabela", chart: "Gráfico" } as const;
type Tab = keyof typeof TABS;

export interface RibbonProps {
  tools: Tools;
  actions: SheetActions;
  charts: ChartActions;
  view: ViewState;
  /** Abre a tela inicial, com os comandos de arquivo. */
  onFile: () => void;
  /** Devolve o teclado à planilha depois de um menu. */
  onLeave: () => void;
}

/** Faixa de opções. Os botões só chamam comandos, que são os mesmos dos atalhos, dos menus e da pesquisa. */
export function Ribbon(props: RibbonProps) {
  const { tools, actions, charts, view, onFile } = props;
  const [chosen, setChosen] = useState<Tab>("home");
  // Recolhida, ela aparece por cima da planilha só enquanto é usada.
  const [isPeeking, setPeeking] = useState(false);
  const element = useRef<HTMLElement>(null);
  // Estas guias só existem com uma tabela ou um gráfico selecionado, como no Excel.
  const hidden: Partial<Record<Tab, boolean>> = { table: actions.table === null || charts.current !== null, chart: charts.current === null };
  const tab = hidden[chosen] ? "home" : chosen;
  const isOpen = !view.collapsed || isPeeking;

  useEffect(() => {
    if (!isPeeking) return;
    const onPointerDown = (event: PointerEvent) => {
      if (!element.current?.contains(event.target as Node)) setPeeking(false);
    };
    window.addEventListener("pointerdown", onPointerDown, true);
    return () => window.removeEventListener("pointerdown", onPointerDown, true);
  }, [isPeeking]);

  return (
    <section ref={element} className={view.collapsed ? "ribbon collapsed" : "ribbon"} aria-label="Faixa de opções">
      <div className="ribbon-tabs" role="tablist">
        <button type="button" className="file-tab" onPointerDown={(event) => event.preventDefault()} onClick={onFile}>
          Arquivo
        </button>
        {(Object.keys(TABS) as Tab[])
          .filter((id) => !hidden[id])
          .map((id) => (
            <button
              key={id}
              type="button"
              role="tab"
              className={id in hidden ? "contextual" : ""}
              aria-selected={isOpen && id === tab}
              onPointerDown={(event) => event.preventDefault()}
              onClick={() => {
                setPeeking(view.collapsed && !(isPeeking && id === tab));
                setChosen(id);
              }}
              onDoubleClick={() => {
                setPeeking(false);
                tools.collapse.run({ x: 0, y: 0 });
              }}
            >
              {TABS[id]}
            </button>
          ))}
        <button
          type="button"
          className="export"
          disabled={tools.export.disabled}
          title={tools.export.disabled ? "Corrija os problemas para exportar" : "Gerar o arquivo do Excel (Ctrl+E)"}
          onPointerDown={(event) => event.preventDefault()}
          onClick={() => tools.export.run({ x: 0, y: 0 })}
        >
          Exportar .xlsx
        </button>
      </div>
      {isOpen && (
        <div className={`ribbon-panel ${tab}-tab`} role="tabpanel" aria-label={TABS[tab]}>
          {tab === "home" && <HomeTab {...props} />}
          {tab === "insert" && <InsertTab {...props} onInserted={() => setChosen("chart")} />}
          {tab === "formulas" && <FormulasTab {...props} />}
          {tab === "data" && <DataTab {...props} />}
          {tab === "view" && <ViewTab {...props} />}
          {tab === "table" && <TableTab {...props} />}
          {tab === "chart" && <ChartTab {...props} />}
        </div>
      )}
    </section>
  );
}
