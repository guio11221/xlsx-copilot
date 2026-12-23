import { Icon } from "../icons/Icon.tsx";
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
        { label: "Recortar", icon: <Icon name="cut" />, shortcut: "Ctrl+X", onSelect: () => onEdit("cut") },
        { label: "Copiar", icon: <Icon name="copy" />, shortcut: "Ctrl+C", onSelect: () => onEdit("copy") },
        { label: "Duplicar", icon: <Icon name="duplicate" />, shortcut: "Ctrl+D", onSelect: charts.duplicate },
        "separator",
        ...CHART_TYPE_LIST.filter((type) => type !== charts.current?.type).map((type) => ({ label: `Mudar para ${CHART_TYPES[type].label.toLowerCase()}`, icon: CHART_TYPES[type].icon, onSelect: () => charts.change({ type }) })),
        "separator",
        { label: "Alternar linhas e colunas", icon: <Icon name="switchLines" />, onSelect: charts.switchLines },
        { label: "Propriedades do gráfico", icon: <Icon name="panel" />, onSelect: onProperties },
        { label: "Excluir gráfico", icon: <Icon name="trash" />, shortcut: "Delete", onSelect: charts.remove },
      ]}
    />
  );
}
