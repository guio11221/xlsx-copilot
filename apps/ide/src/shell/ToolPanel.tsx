import type { ReactNode } from "react";
import { CELL_STYLES } from "../document/cell-styles.ts";
import type { BorderLine } from "../document/style.ts";
import { BorderPicker } from "./BorderPicker.tsx";
import type { SheetActions } from "../sheet-actions.ts";
import { ColorPicker } from "./ColorPicker.tsx";
import { FilterPanel } from "./FilterPanel.tsx";
import { FormatPicker } from "./FormatPicker.tsx";
import { Menu, Popover, type Anchor } from "./Menu.tsx";
import type { PanelKind } from "./tools.ts";

/** Um painel aberto, e onde. */
export type OpenPanel = { kind: PanelKind | "list"; anchor: Anchor } | { kind: "filter"; anchor: Anchor; col: number };

interface ToolPanelProps {
  panel: OpenPanel;
  actions: SheetActions;
  /** O traçado escolhido por último, que continua valendo para as próximas bordas. */
  line: BorderLine;
  onLine: (line: BorderLine) => void;
  onSymbol: (symbol: string) => void;
  onClose: () => void;
}

/** O painel de um comando, embaixo do botão que o abriu. */
export function ToolPanel({ panel, actions, line, onLine, onSymbol, onClose }: ToolPanelProps) {
  const { anchor } = panel;
  const style = actions.activeCell?.style;
  const popover = (className: string, children: ReactNode) => (
    <Popover anchor={anchor} onClose={onClose} className={className}>
      {children}
    </Popover>
  );
  const pick = (apply: () => void) => {
    apply();
    onClose();
  };
  switch (panel.kind) {
    case "formats":
      return <FormatPicker anchor={anchor} cell={actions.activeCell} onApply={actions.formatCells} onClose={onClose} />;
    case "list": {
      const current = actions.editTextAt(actions.activePosition);
      const options = (actions.activeOptions() ?? []).slice(0, MAX_OPTIONS);
      return (
        <Menu
          anchor={anchor}
          onClose={onClose}
          items={options.length === 0
            ? [{ label: "A lista está vazia", disabled: true, onSelect: onClose }]
            : options.map((option) => ({ label: option.text, checked: option.text === current, onSelect: () => actions.pickOption(option) }))}
        />
      );
    }
    case "filter":
      return <FilterPanel anchor={anchor} col={panel.col} actions={actions} onClose={onClose} />;
    case "fill":
      return popover("", <ColorPicker value={style?.fill} noneLabel="Sem preenchimento" onPick={(fill) => pick(() => actions.styleCells({ fill }))} />);
    case "color":
      return popover("", <ColorPicker value={style?.color} noneLabel="Automática" onPick={(color) => pick(() => actions.styleCells({ color }))} />);
    case "borders":
      return popover("border-picker", <BorderPicker line={line} onLine={onLine} onPick={(kind) => actions.setBorders(kind, line)} />);
    case "styles":
      return popover(
        "style-gallery",
        CELL_STYLES.map(({ label, styles }) => (
          <div key={label} role="group" aria-label={label}>
            <h4>{label}</h4>
            {Object.entries(styles).map(([name, change]) => (
              <button key={name} type="button" onClick={() => pick(() => actions.styleCells(change))}>
                <span
                  style={{
                    ...(change.fill && { backgroundColor: change.fill }),
                    ...(change.color && { color: change.color }),
                    fontWeight: change.bold ? 700 : 400,
                    fontStyle: change.italic ? "italic" : "normal",
                    fontSize: change.fontSize ? Math.min(change.fontSize, 17) : 13,
                    ...Object.fromEntries((change.borders ?? []).map((side) => {
                      const { style: stroke = "thin", color = "#000000" } = change.borderLines?.[side] ?? {};
                      return [`border${side[0]!.toUpperCase()}${side.slice(1)}`, `${{ medium: "2px solid", double: "3px double", dotted: "1px dotted" }[stroke as string] ?? "1px solid"} ${color}`];
                    })),
                  }}
                >
                  {name}
                </span>
              </button>
            ))}
          </div>
        )),
      );
    case "symbols":
      return popover(
        "symbol-picker",
        Object.entries(SYMBOLS).map(([label, symbols]) => (
          <div key={label} role="group" aria-label={label}>
            <h4>{label}</h4>
            {[...symbols].map((symbol) => (
              <button key={symbol} type="button" title={symbol} onClick={() => pick(() => onSymbol(symbol))}>
                {symbol}
              </button>
            ))}
          </div>
        )),
      );
  }
}

/** Uma lista maior que esta não se percorre com os olhos, e digitar é mais rápido. */
const MAX_OPTIONS = 1000;

const SYMBOLS: Record<string, string> = {
  "Mais usados": "✓✗•→←↑↓★☆●○■□▲▼",
  "Medidas e contas": "°ºª²³±×÷≈≠≤≥∞√∑µΩπ½¼¾‰",
  "Moedas e escrita": "€£¥¢©®™§¶†–—…«»",
};
