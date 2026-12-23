import { Copy20Regular, Cut20Regular, Delete20Regular, PanelRight20Regular, SquareMultiple20Regular, TableSwitch20Regular } from "@fluentui/react-icons";
import { Menu, type Anchor } from "../shell/Menu.tsx";
import type { ChartActions } from "./chart-actions.ts";
import { CHART_TYPE_LIST, CHART_TYPES } from "./types.tsx";

interface ChartMenuProps {
  anchor: Anchor;
  charts: ChartActions;
  onEdit: (action: "cut" | "copy") => void;
  onProperties: () => void;
  onClose: () => void;
}

/** Menu do botão direito sobre um gráfico. */
export function ChartMenu({ anchor, charts, onEdit, onProperties, onClose }: ChartMenuProps) {
  return (
    <Menu
      anchor={anchor}
      onClose={onClose}
      items={[
        { label: "Recortar", icon: <Cut20Regular />, shortcut: "Ctrl+X", onSelect: () => onEdit("cut") },
        { label: "Copiar", icon: <Copy20Regular />, shortcut: "Ctrl+C", onSelect: () => onEdit("copy") },
        { label: "Duplicar", icon: <SquareMultiple20Regular />, shortcut: "Ctrl+D", onSelect: charts.duplicate },
        "separator",
        ...CHART_TYPE_LIST.filter((type) => type !== charts.current?.type).map((type) => ({ label: `Mudar para ${CHART_TYPES[type].label.toLowerCase()}`, icon: CHART_TYPES[type].icon, onSelect: () => charts.change({ type }) })),
        "separator",
        { label: "Alternar linhas e colunas", icon: <TableSwitch20Regular />, onSelect: charts.switchLines },
        { label: "Propriedades do gráfico", icon: <PanelRight20Regular />, onSelect: onProperties },
        { label: "Excluir gráfico", icon: <Delete20Regular />, shortcut: "Delete", onSelect: charts.remove },
      ]}
    />
  );
}
