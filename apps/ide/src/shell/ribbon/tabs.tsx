import { FUNCTIONS } from "@xlsx-copilot/core";
import { CHART_TYPE_LIST, CHART_TYPES } from "../../chart/types.tsx";
import { FUNCTION_GROUPS } from "../../editing/function-groups.ts";
import { Icon } from "../../icons/Icon.tsx";
import { CommandButton, MenuButton, menuOf, ToolButton } from "../controls.tsx";
import { Columns, Group, Rows } from "./layout.tsx";
import type { RibbonProps } from "./Ribbon.tsx";

export function InsertTab({ tools: t, charts, onInserted }: RibbonProps & { onInserted: () => void }) {
  const insert = (type: (typeof CHART_TYPE_LIST)[number]) => () => {
    if (charts.insert(type)) onInserted();
  };
  return (
    <>
      <Group label="Tabelas">
        <CommandButton size="large" tool={t.createTable} icon={<Icon name="tableLarge" />} />
      </Group>
      <Group label="Gráficos">
        <ToolButton size="large" label="Gráfico de colunas" text="Colunas" icon={<Icon name="columnChartLarge" />} onClick={insert("column")} />
        <Columns>
          {CHART_TYPE_LIST.filter((type) => type !== "column").map((type) => (
            <ToolButton key={type} label={`Gráfico de ${CHART_TYPES[type].label.toLowerCase()}`} text={CHART_TYPES[type].label} icon={CHART_TYPES[type].icon} onClick={insert(type)} />
          ))}
        </Columns>
      </Group>
      <Group label="Planilha">
        <CommandButton size="large" tool={t.addSheet} icon={<Icon name="addSheetLarge" />} />
        <Rows>
          <CommandButton tool={t.insertRows} named />
          <CommandButton tool={t.insertColumns} named />
        </Rows>
      </Group>
      <Group label="Na Célula">
        <Rows>
          <CommandButton tool={t.date} named />
          <CommandButton tool={t.time} named />
        </Rows>
        <CommandButton tool={t.symbols} named drop />
      </Group>
    </>
  );
}

export function FormulasTab({ tools: t, actions, onLeave }: RibbonProps) {
  return (
    <>
      <Group label="Biblioteca de Funções">
        <CommandButton size="large" tool={t.insertFunction} icon={<Icon name="functionLarge" />} />
        <div className="split-tool">
          <CommandButton size="large" tool={t.sum} icon={<Icon name="sumLarge" />} named={false} />
          <MenuButton label="Outros cálculos" text="Soma" onClosed={onLeave} items={menuOf(t.sum, t.average, t.count, t.max, t.min)} />
        </div>
        <Columns>
          {Object.entries(FUNCTION_GROUPS).map(([group, names]) => (
            <MenuButton
              key={group}
              label={group}
              text={group}
              onClosed={onLeave}
              items={names.map((name) => ({ label: FUNCTIONS[name].portuguese, shortcut: FUNCTIONS[name].description, onSelect: () => actions.insertFunction(name) }))}
            />
          ))}
        </Columns>
      </Group>
      <Group label="Conferência">
        <Rows>
          <CommandButton tool={t.showFormulas} named />
          <CommandButton tool={t.traceSources} named />
        </Rows>
        <CommandButton tool={t.nextError} named />
      </Group>
    </>
  );
}

export function DataTab({ tools: t }: RibbonProps) {
  return (
    <>
      <Group label="Classificar e Filtrar">
        <Rows>
          <CommandButton tool={t.sortAscending} named />
          <CommandButton tool={t.sortDescending} named />
        </Rows>
        <CommandButton tool={t.sortCustom} named />
        <CommandButton size="large" tool={t.filter} icon={<Icon name="filterLarge" />} />
        <Rows>
          <CommandButton tool={t.filterByValue} named />
          <CommandButton tool={t.clearFilter} named />
        </Rows>
      </Group>
      <Group label="Ferramentas de Dados">
        <CommandButton size="large" tool={{ ...t.splitText, text: "Dividir texto" }} icon={<Icon name="splitLarge" />} />
        <Rows>
          <CommandButton tool={t.removeDuplicates} named />
          <CommandButton tool={t.toNumbers} named />
        </Rows>
        <Rows>
          <CommandButton tool={t.validation} named />
          <CommandButton tool={t.nextInvalid} named />
        </Rows>
        <CommandButton tool={t.goalSeek} named />
      </Group>
      <Group label="Texto">
        <Columns>
          <CommandButton tool={t.upperCase} named />
          <CommandButton tool={t.lowerCase} named />
          <CommandButton tool={t.titleCase} named />
          <CommandButton tool={t.trimText} named />
        </Columns>
      </Group>
    </>
  );
}

export function ViewTab({ tools: t, onLeave }: RibbonProps) {
  return (
    <>
      <Group label="Mostrar">
        <Columns>
          <CommandButton tool={t.gridlines} named />
          <CommandButton tool={t.formulaBar} named />
          <CommandButton tool={t.panel} named />
          <CommandButton tool={t.showFormulas} named />
        </Columns>
      </Group>
      <Group label="Zoom">
        <Columns>
          <CommandButton tool={t.zoomIn} named />
          <CommandButton tool={t.zoomOut} named />
          <CommandButton tool={t.zoomNormal} named />
          <CommandButton tool={t.zoomSelection} named />
        </Columns>
      </Group>
      <Group label="Janela">
        <MenuButton
          size="large"
          label="Congelar painéis"
          text="Congelar"
          pressed={!t.unfreeze.disabled}
          icon={<Icon name="freezeLarge" />}
          onClosed={onLeave}
          items={menuOf(t.freezeCell, t.freezeRow, t.freezeColumn, "separator", t.unfreeze)}
        />
        <Rows>
          <CommandButton tool={t.fullScreen} named />
          <CommandButton tool={t.collapse} named />
        </Rows>
      </Group>
    </>
  );
}

export function TableTab({ tools: t }: RibbonProps) {
  return (
    <>
      <Group label="Coluna">
        <CommandButton tool={t.panel} named />
        <Rows>
          <CommandButton tool={t.sortAscending} named />
          <CommandButton tool={t.sortDescending} named />
        </Rows>
      </Group>
      <Group label="Linhas e Colunas">
        <Columns>
          <CommandButton tool={t.tableRowAtEnd} named />
          <CommandButton tool={t.tableColumn} named />
          <CommandButton tool={t.deleteTableRow} named />
          <CommandButton tool={t.deleteTableColumn} named />
        </Columns>
      </Group>
      <Group label="Tabela">
        <CommandButton size="large" tool={t.filter} icon={<Icon name="filterLarge" />} />
        <Rows>
          <CommandButton tool={t.totals} named />
          <CommandButton tool={t.convertToRange} named />
        </Rows>
      </Group>
    </>
  );
}
