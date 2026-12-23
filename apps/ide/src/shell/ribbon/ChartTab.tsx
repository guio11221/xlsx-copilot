import { canStack, CHART_TYPE_LIST, CHART_TYPES, hasAxes } from "../../chart/types.tsx";
import { Icon } from "../../icons/Icon.tsx";
import { CommandButton, MenuButton, ToolButton } from "../controls.tsx";
import type { MenuItem } from "../Menu.tsx";
import { Columns, Group, Rows } from "./layout.tsx";
import type { RibbonProps } from "./Ribbon.tsx";

const LEGENDS = { bottom: "Embaixo", top: "Em cima", right: "À direita", left: "À esquerda", none: "Sem legenda" } as const;

export function ChartTab({ tools, charts, onLeave }: RibbonProps) {
  const chart = charts.current!;
  const stacks: MenuItem[] = [
    { label: chart.type === "column" || chart.type === "bar" ? "Lado a lado" : "Sobrepostas", onSelect: () => charts.change({ stack: null }) },
    { label: "Empilhadas", onSelect: () => charts.change({ stack: "normal" }) },
    { label: "Empilhadas até 100%", onSelect: () => charts.change({ stack: "percent" }) },
  ];
  const legends = Object.entries(LEGENDS).map(([id, label]) => ({ label, onSelect: () => charts.change({ legend: id as keyof typeof LEGENDS }) }));
  return (
    <>
      <Group label="Tipo">
        <Columns>
          {CHART_TYPE_LIST.map((type) => (
            <ToolButton key={type} label={`Mudar para ${CHART_TYPES[type].label.toLowerCase()}`} text={CHART_TYPES[type].label} icon={CHART_TYPES[type].icon} pressed={chart.type === type} onClick={() => charts.change({ type })} />
          ))}
        </Columns>
      </Group>
      <Group label="Dados">
        <Rows>
          <ToolButton label="Alternar linhas e colunas" text="Alternar linhas e colunas" icon={<Icon name="switchLines" />} onClick={charts.switchLines} />
          <MenuButton label="Empilhar séries" text="Séries" icon={<Icon name="stack" />} disabled={!canStack(chart.type)} items={stacks} onClosed={onLeave} />
        </Rows>
      </Group>
      <Group label="Elementos">
        <Rows>
          <MenuButton label="Legenda" text="Legenda" icon={<Icon name="legend" />} items={legends} onClosed={onLeave} />
          <ToolButton label="Mostrar os valores no gráfico" text={hasAxes(chart.type) ? "Valores" : "Porcentagens"} icon={<Icon name="valueLabels" />} pressed={chart.labels ?? false} onClick={() => charts.change({ labels: chart.labels ? null : true })} />
        </Rows>
        <CommandButton tool={tools.panel} named />
      </Group>
      <Group label="Gráfico">
        <Rows>
          <ToolButton label="Duplicar gráfico" shortcut="Ctrl+D" text="Duplicar" icon={<Icon name="duplicate" />} onClick={charts.duplicate} />
          <ToolButton label="Excluir gráfico" shortcut="Delete" text="Excluir" icon={<Icon name="trash" />} onClick={charts.remove} />
        </Rows>
      </Group>
    </>
  );
}
