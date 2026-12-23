import {
  AlignBottom20Regular, AlignCenterVertical20Regular, AlignTop20Regular, ArrowSwap20Regular, PaintBrush20Regular, TableMultiple20Regular,
  Autosum20Regular, BorderAll20Regular, BorderBottom20Regular, BorderNone20Regular, BorderOutside20Regular, ClipboardPaste32Regular, Copy20Regular, Cut20Regular, DecimalArrowLeft20Regular,
  DecimalArrowRight20Regular, Eraser20Regular, FontDecrease20Regular,
  FontIncrease20Regular, Grid20Regular, MathFormula32Regular, Money20Regular, PaintBucket20Regular, PanelRight20Regular,
  Search20Regular, Table32Regular, TableAdd20Regular, TableCellsMerge20Regular, TableCellsSplit20Regular, TableDeleteColumn20Regular, TableFreezeColumn20Regular,
  TableFreezeColumnAndRow20Regular, TableFreezeRow20Regular,
  TableDeleteRow20Regular, TableDismiss20Regular, TableInsertColumn20Regular, TableInsertRow20Regular, TextAlignCenter20Regular,
  TextAlignLeft20Regular, TextAlignRight20Regular, TextBold20Regular, TextColor20Regular, TextItalic20Regular, TextPercent20Regular,
  TextSortAscending20Regular, TextSortDescending20Regular, TextStrikethrough20Regular, TextUnderline20Regular, TextWrap20Regular, ZoomIn20Regular,
  DataBarVertical32Regular, Delete20Regular, SquareMultiple20Regular, StackVertical20Regular, TableSwitch20Regular, TagMultiple20Regular, TextNumberListLtr20Regular,
} from "@fluentui/react-icons";
import { FUNCTIONS, type NumericFormat } from "@xlsx-copilot/core";
import { useState, type ReactNode } from "react";
import type { ChartActions } from "../chart/chart-actions.ts";
import { canStack, CHART_TYPE_LIST, CHART_TYPES, hasAxes } from "../chart/types.tsx";
import { FUNCTION_GROUPS } from "../editing/function-groups.ts";
import { DEFAULT_FONT, DEFAULT_FONT_SIZE, fontSizeOf, verticalAlignOf } from "../grid/text.ts";
import type { SheetActions } from "../sheet-actions.ts";
import { ColorPicker } from "./ColorPicker.tsx";
import { MenuButton, PopoverButton, ToolButton } from "./controls.tsx";
import type { MenuItem } from "./Menu.tsx";

const TABS = { home: "Página Inicial", insert: "Inserir", formulas: "Fórmulas", data: "Dados", view: "Exibir", table: "Tabela", chart: "Gráfico" } as const;
type Tab = keyof typeof TABS;

const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];

/** Letras que vêm com o Windows ou com o Office. */
const FONTS = [
  "Arial", "Arial Narrow", "Bahnschrift", "Book Antiqua", "Calibri", "Cambria", "Candara", "Century Gothic", "Consolas", "Constantia", "Corbel", "Courier New", "Franklin Gothic Medium",
  "Garamond", "Georgia", "Palatino Linotype", "Segoe UI", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana",
];

const FORMATS: Record<string, { label: string; format: NumericFormat | null }> = {
  general: { label: "Geral", format: null },
  number: { label: "Número", format: { type: "number", decimals: 2 } },
  BRL: { label: "Moeda (R$)", format: { type: "currency", currency: "BRL" } },
  USD: { label: "Moeda ($)", format: { type: "currency", currency: "USD" } },
  EUR: { label: "Moeda (€)", format: { type: "currency", currency: "EUR" } },
  percent: { label: "Porcentagem", format: { type: "percent" } },
  date: { label: "Data", format: { type: "date" } },
};

interface RibbonProps {
  actions: SheetActions;
  charts: ChartActions;
  /** Abre a tela inicial, com os comandos de arquivo. */
  onFile: () => void;
  onExport: () => void;
  canExport: boolean;
  onEdit: (action: "cut" | "copy" | "paste") => void;
  onFind: () => void;
  onReplace: () => void;
  /** Liga ou desliga o pincel, que leva a aparência da seleção para a próxima. */
  onPainter: () => void;
  isPainting: boolean;
  onAddSheet: () => void;
  /** Devolve o teclado à planilha depois de um menu. */
  onLeave: () => void;
  view: { gridlines: boolean; panel: boolean };
  onView: (change: { gridlines?: boolean; panel?: boolean }) => void;
  onZoom: (zoom: number) => void;
}

/** Faixa de opções. Os botões só chamam ações, que são as mesmas dos atalhos. */
export function Ribbon(props: RibbonProps) {
  const { actions, charts, onFile, onExport, canExport } = props;
  const [chosen, setChosen] = useState<Tab>("home");
  // Estas guias só existem com uma tabela ou um gráfico selecionado, como no Excel.
  const hidden: Partial<Record<Tab, boolean>> = { table: actions.table === null || charts.current !== null, chart: charts.current === null };
  const tab = hidden[chosen] ? "home" : chosen;

  return (
    <section className="ribbon" aria-label="Faixa de opções">
      <div className="ribbon-tabs" role="tablist">
        <button
          type="button"
          className="file-tab"
          onPointerDown={(event) => event.preventDefault()}
          onClick={onFile}
        >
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
              aria-selected={id === tab}
              onPointerDown={(event) => event.preventDefault()}
              onClick={() => setChosen(id)}
            >
              {TABS[id]}
            </button>
          ))}
        <button
          type="button"
          className="export"
          disabled={!canExport}
          title={canExport ? "Gerar o arquivo do Excel (Ctrl+E)" : "Corrija os problemas para exportar"}
          onPointerDown={(event) => event.preventDefault()}
          onClick={onExport}
        >
          Exportar .xlsx
        </button>
      </div>
      <div className={`ribbon-panel ${tab}-tab`} role="tabpanel" aria-label={TABS[tab]}>
        {tab === "home" && <HomeTab {...props} />}
        {tab === "insert" && <InsertTab {...props} onInserted={() => setChosen("chart")} />}
        {tab === "formulas" && <FormulasTab {...props} />}
        {tab === "data" && <DataTab {...props} />}
        {tab === "view" && <ViewTab {...props} />}
        {tab === "table" && <TableTab {...props} />}
        {tab === "chart" && <ChartTab {...props} />}
      </div>
    </section>
  );
}

function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="ribbon-group" role="group" aria-label={label}>
      <div className="ribbon-tools">{children}</div>
      <span aria-hidden="true">{label}</span>
    </div>
  );
}

const Rows = ({ children }: { children: ReactNode }) => <div className="tool-rows">{children}</div>;
const Row = ({ children }: { children: ReactNode }) => <div className="tool-row">{children}</div>;

function HomeTab({ actions, onEdit, onFind, onReplace, onPainter, isPainting, onLeave }: RibbonProps) {
  const cell = actions.activeCell;
  const style = cell?.style;
  const role = cell?.role;
  const isBold = style?.bold ?? (role === "title" || role === "header" || role === "summary");
  const isItalic = style?.italic ?? role === "note";
  const font = style?.font ?? DEFAULT_FONT;
  const fontSize = cell ? fontSizeOf(cell) : DEFAULT_FONT_SIZE;
  const vertical = cell ? verticalAlignOf(cell) : "bottom";
  // Embaixo já é o padrão, a não ser no título de uma tabela.
  const alignVertical = (value: "top" | "middle" | "bottom") => () => actions.styleCells({ verticalAlign: value === "bottom" && role !== "header" ? null : value });
  const stepSize = (direction: 1 | -1) => {
    const next = direction === 1 ? FONT_SIZES.find((size) => size > fontSize) : FONT_SIZES.findLast((size) => size < fontSize);
    if (next) actions.styleCells({ fontSize: next });
  };
  const align = (value: "left" | "center" | "right") => () => actions.styleCells({ align: style?.align === value ? null : value });
  const format = cell?.format;
  const formatId = !format ? "general" : format.type === "currency" ? format.currency : format.type;

  return (
    <>
      <Group label="Área de Transferência">
        <ToolButton size="large" label="Colar" shortcut="Ctrl+V" icon={<ClipboardPaste32Regular />} text="Colar" onClick={() => onEdit("paste")} />
        <Rows>
          <Row>
            <ToolButton label="Recortar" shortcut="Ctrl+X" icon={<Cut20Regular />} onClick={() => onEdit("cut")} />
            <ToolButton label="Copiar" shortcut="Ctrl+C" icon={<Copy20Regular />} onClick={() => onEdit("copy")} />
          </Row>
          <ToolButton label="Pincel: repetir a aparência em outras células" pressed={isPainting} icon={<PaintBrush20Regular />} text="Pincel" onClick={onPainter} />
        </Rows>
      </Group>
      <Group label="Fonte">
        <Rows>
          <Row>
            <select
              aria-label="Fonte"
              title="Fonte"
              className="font"
              value={font}
              onChange={(event) => {
                actions.styleCells({ font: event.target.value === DEFAULT_FONT ? null : event.target.value });
                onLeave();
              }}
            >
              {[...new Set([...FONTS, font])].sort((a, b) => a.localeCompare(b)).map((name) => (
                <option key={name} style={{ fontFamily: `"${name}"` }}>{name}</option>
              ))}
            </select>
            <select
              aria-label="Tamanho da fonte"
              title="Tamanho da fonte"
              value={fontSize}
              onChange={(event) => {
                actions.styleCells({ fontSize: Number(event.target.value) });
                onLeave();
              }}
            >
              {[...new Set([...FONT_SIZES, fontSize])].sort((a, b) => a - b).map((size) => (
                <option key={size}>{size}</option>
              ))}
            </select>
            <ToolButton label="Aumentar fonte" icon={<FontIncrease20Regular />} onClick={() => stepSize(1)} />
            <ToolButton label="Diminuir fonte" icon={<FontDecrease20Regular />} onClick={() => stepSize(-1)} />
          </Row>
          <Row>
            <ToolButton label="Negrito" shortcut="Ctrl+B" pressed={isBold} icon={<TextBold20Regular />} onClick={() => actions.styleCells({ bold: !isBold })} />
            <ToolButton label="Itálico" shortcut="Ctrl+I" pressed={isItalic} icon={<TextItalic20Regular />} onClick={() => actions.styleCells({ italic: !isItalic })} />
            <ToolButton label="Sublinhado" shortcut="Ctrl+U" pressed={style?.underline === true} icon={<TextUnderline20Regular />} onClick={() => actions.styleCells({ underline: !style?.underline })} />
            <ToolButton label="Tachado" shortcut="Ctrl+5" pressed={style?.strike === true} icon={<TextStrikethrough20Regular />} onClick={() => actions.styleCells({ strike: style?.strike ? null : true })} />
            <MenuButton
              label="Bordas"
              icon={<BorderAll20Regular />}
              onClosed={onLeave}
              items={[
                { label: "Todas as bordas", icon: <BorderAll20Regular />, onSelect: () => actions.setBorders("all") },
                { label: "Bordas externas", icon: <BorderOutside20Regular />, onSelect: () => actions.setBorders("outer") },
                { label: "Borda inferior", icon: <BorderBottom20Regular />, onSelect: () => actions.setBorders("bottom") },
                { label: "Sem borda", icon: <BorderNone20Regular />, onSelect: () => actions.setBorders("none") },
              ]}
            />
            <PopoverButton label="Cor de preenchimento" icon={<ColorIcon icon={<PaintBucket20Regular />} color={style?.fill} />} onClosed={onLeave}>
              {(close) => (
                <ColorPicker
                  value={style?.fill}
                  noneLabel="Sem preenchimento"
                  onPick={(fill) => {
                    actions.styleCells({ fill });
                    close();
                  }}
                />
              )}
            </PopoverButton>
            <PopoverButton label="Cor da fonte" icon={<ColorIcon icon={<TextColor20Regular />} color={style?.color ?? "#000000"} />} onClosed={onLeave}>
              {(close) => (
                <ColorPicker
                  value={style?.color}
                  noneLabel="Automática"
                  onPick={(color) => {
                    actions.styleCells({ color });
                    close();
                  }}
                />
              )}
            </PopoverButton>
          </Row>
        </Rows>
      </Group>
      <Group label="Alinhamento">
        <Rows>
          <Row>
            <ToolButton label="Alinhar em cima" pressed={vertical === "top"} icon={<AlignTop20Regular />} onClick={alignVertical("top")} />
            <ToolButton label="Alinhar no meio" pressed={vertical === "middle"} icon={<AlignCenterVertical20Regular />} onClick={alignVertical("middle")} />
            <ToolButton label="Alinhar embaixo" pressed={vertical === "bottom"} icon={<AlignBottom20Regular />} onClick={alignVertical("bottom")} />
            <ToolButton
              label="Quebrar texto automaticamente"
              text="Quebrar texto"
              pressed={style?.wrap === true}
              icon={<TextWrap20Regular />}
              onClick={() => actions.styleCells({ wrap: style?.wrap ? null : true })}
            />
          </Row>
          <Row>
            <ToolButton label="Alinhar à esquerda" pressed={style?.align === "left"} icon={<TextAlignLeft20Regular />} onClick={align("left")} />
            <ToolButton label="Centralizar" pressed={style?.align === "center"} icon={<TextAlignCenter20Regular />} onClick={align("center")} />
            <ToolButton label="Alinhar à direita" pressed={style?.align === "right"} icon={<TextAlignRight20Regular />} onClick={align("right")} />
            <ToolButton
              label="Mesclar e centralizar"
              text="Mesclar"
              pressed={actions.isMerged}
              icon={<TableCellsMerge20Regular />}
              onClick={() => (actions.isMerged ? actions.unmerge() : actions.merge("center"))}
            />
            <MenuButton
              label="Opções de mesclagem"
              onClosed={onLeave}
              items={[
                { label: "Mesclar e centralizar", icon: <TableCellsMerge20Regular />, onSelect: () => actions.merge("center") },
                { label: "Mesclar cada linha", onSelect: () => actions.merge("across") },
                { label: "Mesclar células", onSelect: () => actions.merge("all") },
                "separator",
                { label: "Desfazer mesclagem", icon: <TableCellsSplit20Regular />, disabled: !actions.isMerged, onSelect: actions.unmerge },
              ]}
            />
          </Row>
        </Rows>
      </Group>
      <Group label="Número">
        <Rows>
          <select
            aria-label="Formato de número"
            title="Formato de número"
            className="wide"
            value={formatId}
            onChange={(event) => {
              actions.formatCells(FORMATS[event.target.value]!.format);
              onLeave();
            }}
          >
            {Object.entries(FORMATS).map(([id, { label }]) => (
              <option key={id} value={id}>{label}</option>
            ))}
          </select>
          <Row>
            <ToolButton label="Formato de moeda" icon={<Money20Regular />} onClick={() => actions.formatCells({ type: "currency", currency: "BRL" })} />
            <ToolButton label="Formato de porcentagem" icon={<TextPercent20Regular />} onClick={() => actions.formatCells({ type: "percent", decimals: 0 })} />
            <ToolButton label="Aumentar casas decimais" icon={<DecimalArrowLeft20Regular />} onClick={() => actions.changeDecimals(1)} />
            <ToolButton label="Diminuir casas decimais" icon={<DecimalArrowRight20Regular />} onClick={() => actions.changeDecimals(-1)} />
          </Row>
        </Rows>
      </Group>
      <Group label="Células">
        <Rows>
          <MenuButton label="Inserir células" text="Inserir" icon={<TableInsertRow20Regular />} onClosed={onLeave} items={insertItems(actions)} />
          <MenuButton label="Excluir células" text="Excluir" icon={<TableDeleteRow20Regular />} onClosed={onLeave} items={deleteItems(actions)} />
        </Rows>
      </Group>
      <Group label="Edição">
        <Rows>
          <Row>
            <ToolButton label="AutoSoma" shortcut="Alt+=" text="Soma" icon={<Autosum20Regular />} onClick={() => actions.autoSum("SUM")} />
            <MenuButton label="Outros cálculos" onClosed={onLeave} items={quickCalculations(actions)} />
          </Row>
          <MenuButton
            label="Limpar"
            text="Limpar"
            icon={<Eraser20Regular />}
            onClosed={onLeave}
            items={[
              { label: "Limpar tudo", onSelect: actions.clearAll },
              { label: "Limpar formatos", onSelect: actions.clearStyles },
              { label: "Limpar conteúdo", shortcut: "Delete", onSelect: actions.clearContents },
            ]}
          />
        </Rows>
        <Rows>
          <ToolButton label="Localizar" shortcut="Ctrl+F" text="Localizar" icon={<Search20Regular />} onClick={onFind} />
          <ToolButton label="Substituir" shortcut="Ctrl+H" text="Substituir" icon={<ArrowSwap20Regular />} onClick={onReplace} />
        </Rows>
      </Group>
    </>
  );
}

function ColorIcon({ icon, color }: { icon: ReactNode; color: string | undefined }) {
  return (
    <span className="color-icon">
      {icon}
      <i style={{ backgroundColor: color ?? "transparent" }} />
    </span>
  );
}

const quickCalculations = (actions: SheetActions): MenuItem[] =>
  (["SUM", "AVERAGE", "COUNT", "MAX", "MIN"] as const).map((name) => ({
    label: { SUM: "Soma", AVERAGE: "Média", COUNT: "Contar números", MAX: "Máximo", MIN: "Mínimo" }[name],
    onSelect: () => actions.autoSum(name),
  }));

export function insertItems(actions: SheetActions): MenuItem[] {
  return [
    { label: "Linhas da planilha", icon: <TableInsertRow20Regular />, onSelect: () => actions.insertLines("row") },
    { label: "Colunas da planilha", icon: <TableInsertColumn20Regular />, onSelect: () => actions.insertLines("col") },
    ...(actions.table
      ? ([
          "separator",
          { label: "Linhas da tabela, acima", onSelect: () => actions.onTable("insertRow") },
          { label: "Coluna da tabela, à esquerda", onSelect: () => actions.onTable("insertColumn") },
        ] satisfies MenuItem[])
      : []),
  ];
}

export function deleteItems(actions: SheetActions): MenuItem[] {
  return [
    { label: "Linhas da planilha", icon: <TableDeleteRow20Regular />, onSelect: () => actions.deleteLines("row") },
    { label: "Colunas da planilha", icon: <TableDeleteColumn20Regular />, onSelect: () => actions.deleteLines("col") },
    ...(actions.table
      ? ([
          "separator",
          { label: "Linhas da tabela", onSelect: () => actions.onTable("deleteRow") },
          { label: "Coluna da tabela", onSelect: () => actions.onTable("deleteColumn") },
        ] satisfies MenuItem[])
      : []),
  ];
}

const LEGENDS = { bottom: "Embaixo", top: "Em cima", right: "À direita", left: "À esquerda", none: "Sem legenda" } as const;

function ChartTab({ charts, view, onView, onLeave }: RibbonProps) {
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
        <div className="tool-columns">
          {CHART_TYPE_LIST.map((type) => (
            <ToolButton key={type} label={`Mudar para ${CHART_TYPES[type].label.toLowerCase()}`} text={CHART_TYPES[type].label} icon={CHART_TYPES[type].icon} pressed={chart.type === type} onClick={() => charts.change({ type })} />
          ))}
        </div>
      </Group>
      <Group label="Dados">
        <Rows>
          <ToolButton label="Alternar linhas e colunas" text="Alternar linhas e colunas" icon={<TableSwitch20Regular />} onClick={charts.switchLines} />
          <MenuButton label="Empilhar séries" text="Séries" icon={<StackVertical20Regular />} disabled={!canStack(chart.type)} items={stacks} onClosed={onLeave} />
        </Rows>
      </Group>
      <Group label="Elementos">
        <Rows>
          <MenuButton label="Legenda" text="Legenda" icon={<TextNumberListLtr20Regular />} items={legends} onClosed={onLeave} />
          <ToolButton label="Mostrar os valores no gráfico" text={hasAxes(chart.type) ? "Valores" : "Porcentagens"} icon={<TagMultiple20Regular />} pressed={chart.labels ?? false} onClick={() => charts.change({ labels: chart.labels ? null : true })} />
        </Rows>
        <ToolButton label="Painel de propriedades" text="Propriedades" icon={<PanelRight20Regular />} pressed={view.panel} onClick={() => onView({ panel: !view.panel })} />
      </Group>
      <Group label="Gráfico">
        <Rows>
          <ToolButton label="Duplicar gráfico" shortcut="Ctrl+D" text="Duplicar" icon={<SquareMultiple20Regular />} onClick={charts.duplicate} />
          <ToolButton label="Excluir gráfico" shortcut="Delete" text="Excluir" icon={<Delete20Regular />} onClick={charts.remove} />
        </Rows>
      </Group>
    </>
  );
}

function InsertTab({ actions, charts, onAddSheet, onInserted }: RibbonProps & { onInserted: () => void }) {
  const insert = (type: (typeof CHART_TYPE_LIST)[number]) => () => {
    if (charts.insert(type)) onInserted();
  };
  return (
    <>
      <Group label="Tabelas">
        <ToolButton size="large" label="Tabela" shortcut="Ctrl+T" text="Tabela" icon={<Table32Regular />} disabled={actions.table !== null} onClick={actions.createTable} />
        <p className="ribbon-note">Transforma a seleção em tabela: a fórmula vale para a coluna toda e as linhas novas entram sozinhas nos totais.</p>
      </Group>
      <Group label="Gráficos">
        <ToolButton size="large" label="Gráfico de colunas" text="Colunas" icon={<DataBarVertical32Regular />} onClick={insert("column")} />
        <div className="tool-columns">
          {CHART_TYPE_LIST.filter((type) => type !== "column").map((type) => (
            <ToolButton key={type} label={`Gráfico de ${CHART_TYPES[type].label.toLowerCase()}`} text={CHART_TYPES[type].label} icon={CHART_TYPES[type].icon} onClick={insert(type)} />
          ))}
        </div>
      </Group>
      <Group label="Planilha">
        <Rows>
          <ToolButton label="Inserir linhas" text="Linhas" icon={<TableInsertRow20Regular />} onClick={() => actions.insertLines("row")} />
          <ToolButton label="Inserir colunas" text="Colunas" icon={<TableInsertColumn20Regular />} onClick={() => actions.insertLines("col")} />
        </Rows>
        <ToolButton label="Nova aba" text="Nova aba" icon={<TableAdd20Regular />} onClick={onAddSheet} />
      </Group>
    </>
  );
}

function FormulasTab({ actions, onLeave }: RibbonProps) {
  return (
    <Group label="Biblioteca de Funções">
      <ToolButton size="large" label="AutoSoma" shortcut="Alt+=" text="AutoSoma" icon={<MathFormula32Regular />} onClick={() => actions.autoSum("SUM")} />
      <div className="tool-columns">
        {Object.entries(FUNCTION_GROUPS).map(([group, names]) => (
          <MenuButton
            key={group}
            label={group}
            text={group}
            onClosed={onLeave}
            items={names.map((name) => ({ label: FUNCTIONS[name].portuguese, shortcut: FUNCTIONS[name].description, onSelect: () => actions.insertFunction(name) }))}
          />
        ))}
      </div>
    </Group>
  );
}

function DataTab({ actions, onFind, onReplace }: RibbonProps) {
  return (
    <>
      <Group label="Classificar">
        <Rows>
          <ToolButton label="Classificar em ordem crescente" text="Crescente" icon={<TextSortAscending20Regular />} onClick={() => actions.sort(false)} />
          <ToolButton label="Classificar em ordem decrescente" text="Decrescente" icon={<TextSortDescending20Regular />} onClick={() => actions.sort(true)} />
        </Rows>
        <p className="ribbon-note">Usa a coluna da célula selecionada, e as linhas mudam de lugar inteiras.</p>
      </Group>
      <Group label="Ferramentas de Dados">
        <Rows>
          <ToolButton label="Remover linhas repetidas" text="Remover repetidas" icon={<TableMultiple20Regular />} onClick={actions.removeDuplicates} />
          <ToolButton label="Transformar em tabela" shortcut="Ctrl+T" text="Transformar em tabela" icon={<TableAdd20Regular />} disabled={actions.table !== null} onClick={actions.createTable} />
        </Rows>
      </Group>
      <Group label="Busca">
        <Rows>
          <ToolButton label="Localizar" shortcut="Ctrl+F" text="Localizar" icon={<Search20Regular />} onClick={onFind} />
          <ToolButton label="Substituir" shortcut="Ctrl+H" text="Substituir" icon={<ArrowSwap20Regular />} onClick={onReplace} />
        </Rows>
      </Group>
    </>
  );
}

function ViewTab({ actions, view, onView, onZoom, onLeave }: RibbonProps) {
  return (
    <>
      <Group label="Mostrar">
        <Rows>
          <ToolButton label="Linhas de grade" text="Linhas de grade" pressed={view.gridlines} icon={<Grid20Regular />} onClick={() => onView({ gridlines: !view.gridlines })} />
          <ToolButton label="Painel de propriedades" text="Propriedades" pressed={view.panel} icon={<PanelRight20Regular />} onClick={() => onView({ panel: !view.panel })} />
        </Rows>
      </Group>
      <Group label="Janela">
        <MenuButton
          label="Congelar painéis"
          text="Congelar painéis"
          pressed={actions.isFrozen}
          icon={<TableFreezeColumnAndRow20Regular />}
          onClosed={onLeave}
          items={[
            { label: "Congelar até a célula selecionada", icon: <TableFreezeColumnAndRow20Regular />, onSelect: () => actions.freeze("cell") },
            { label: "Congelar a primeira linha", icon: <TableFreezeRow20Regular />, onSelect: () => actions.freeze("row") },
            { label: "Congelar a primeira coluna", icon: <TableFreezeColumn20Regular />, onSelect: () => actions.freeze("col") },
            "separator",
            { label: "Descongelar painéis", disabled: !actions.isFrozen, onSelect: () => actions.freeze("none") },
          ]}
        />
      </Group>
      <Group label="Zoom">
        <ToolButton label="Zoom de 100%" text="100%" icon={<ZoomIn20Regular />} onClick={() => onZoom(1)} />
      </Group>
    </>
  );
}

function TableTab({ actions, view, onView }: RibbonProps) {
  return (
    <>
      <Group label="Coluna">
        <ToolButton label="Propriedades da coluna" text="Propriedades" pressed={view.panel} icon={<PanelRight20Regular />} onClick={() => onView({ panel: !view.panel })} />
        <Rows>
          <ToolButton label="Classificar em ordem crescente" text="Crescente" icon={<TextSortAscending20Regular />} onClick={() => actions.sort(false)} />
          <ToolButton label="Classificar em ordem decrescente" text="Decrescente" icon={<TextSortDescending20Regular />} onClick={() => actions.sort(true)} />
        </Rows>
      </Group>
      <Group label="Linhas e Colunas">
        <Rows>
          <ToolButton label="Nova linha no fim" text="Linha no fim" icon={<TableInsertRow20Regular />} onClick={() => actions.onTable("appendRow")} />
          <ToolButton label="Inserir coluna à esquerda" text="Coluna à esquerda" icon={<TableInsertColumn20Regular />} onClick={() => actions.onTable("insertColumn")} />
        </Rows>
        <Rows>
          <ToolButton label="Excluir linhas da tabela" text="Excluir linhas" icon={<TableDeleteRow20Regular />} onClick={() => actions.onTable("deleteRow")} />
          <ToolButton label="Excluir coluna da tabela" text="Excluir coluna" icon={<TableDeleteColumn20Regular />} onClick={() => actions.onTable("deleteColumn")} />
        </Rows>
      </Group>
      <Group label="Tabela">
        <Rows>
          <ToolButton label="Linha de totais" text="Linha de totais" icon={<Autosum20Regular />} onClick={() => actions.onTable("toggleTotals")} />
          <ToolButton label="Converter em intervalo" text="Converter em intervalo" icon={<TableDismiss20Regular />} onClick={actions.convertToRange} />
        </Rows>
      </Group>
    </>
  );
}
