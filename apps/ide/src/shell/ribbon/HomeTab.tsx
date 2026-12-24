import type { ReactNode } from "react";
import { QUICK_FORMATS, quickFormatOf } from "../../editing/number-formats.ts";
import { DEFAULT_FONT, DEFAULT_FONT_SIZE, fontSizeOf } from "../../grid/text.ts";
import { Icon } from "../../icons/Icon.tsx";
import { CommandButton, MenuButton, menuOf } from "../controls.tsx";
import { FONT_SIZES } from "../tools.ts";
import { Group, Row, Rows } from "./layout.tsx";
import type { RibbonProps } from "./Ribbon.tsx";

/** Letras que vêm com o Windows ou com o Office. */
const FONTS = [
  "Arial", "Arial Narrow", "Bahnschrift", "Book Antiqua", "Calibri", "Cambria", "Candara", "Century Gothic", "Consolas", "Constantia", "Corbel", "Courier New", "Franklin Gothic Medium",
  "Garamond", "Georgia", "Palatino Linotype", "Segoe UI", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana",
];

export function HomeTab({ tools: t, actions, onLeave }: RibbonProps) {
  const cell = actions.activeCell;
  const style = cell?.style;
  const font = style?.font ?? DEFAULT_FONT;
  const fontSize = cell ? fontSizeOf(cell) : DEFAULT_FONT_SIZE;
  const formatId = quickFormatOf(cell?.format);

  return (
    <>
      <Group label="Área de Transferência">
        <div className="split-tool">
          <CommandButton size="large" tool={t.paste} icon={<Icon name="pasteLarge" />} named={false} />
          <MenuButton label="Opções de colagem" text="Colar" onClosed={onLeave} items={menuOf(t.paste, "separator", t.pasteValues, t.pasteFormulas, t.pasteLooks, t.pasteTransposed)} />
        </div>
        <Rows>
          <Row>
            <CommandButton tool={t.cut} />
            <CommandButton tool={t.copy} />
          </Row>
          <CommandButton tool={t.painter} named />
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
            <CommandButton tool={t.fontGrow} />
            <CommandButton tool={t.fontShrink} />
          </Row>
          <Row>
            <CommandButton tool={t.bold} />
            <CommandButton tool={t.italic} />
            <CommandButton tool={t.underline} />
            <CommandButton tool={t.strike} />
            <CommandButton tool={t.borders} drop />
            <CommandButton tool={t.fill} drop icon={<ColorIcon icon={<Icon name="fillColor" />} color={style?.fill} />} />
            <CommandButton tool={t.color} drop icon={<ColorIcon icon={<Icon name="fontColor" />} color={style?.color ?? "#000000"} />} />
          </Row>
        </Rows>
      </Group>
      <Group label="Alinhamento">
        <Rows>
          <Row>
            <CommandButton tool={t.alignTop} />
            <CommandButton tool={t.alignMiddle} />
            <CommandButton tool={t.alignBottom} />
            <CommandButton tool={t.wrap} named />
          </Row>
          <Row>
            <CommandButton tool={t.alignLeft} />
            <CommandButton tool={t.alignCenter} />
            <CommandButton tool={t.alignRight} />
            <CommandButton tool={t.merge} named />
            <MenuButton
              label="Opções de mesclagem"
              onClosed={onLeave}
              items={[
                { label: "Mesclar e centralizar", icon: <Icon name="merge" />, onSelect: () => actions.merge("center") },
                ...menuOf(t.mergeAcross, t.mergeAll, "separator", t.unmerge),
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
              if (event.target.value === "more") return t.formats.run(event.target.getBoundingClientRect());
              actions.formatCells(QUICK_FORMATS[event.target.value]!.format);
              onLeave();
            }}
          >
            {Object.entries(QUICK_FORMATS).map(([id, { label }]) => (
              <option key={id} value={id}>{label}</option>
            ))}
            {formatId === "custom" && <option value="custom" hidden>Personalizado</option>}
            <option value="more">Mais formatos…</option>
          </select>
          <Row>
            <CommandButton tool={t.currency} />
            <CommandButton tool={t.percent} />
            <CommandButton tool={t.thousands} />
            <CommandButton tool={t.moreDecimals} />
            <CommandButton tool={t.fewerDecimals} />
          </Row>
        </Rows>
      </Group>
      <Group label="Estilo">
        <CommandButton size="large" tool={t.styles} icon={<Icon name="stylesLarge" />} drop />
        <MenuButton
          size="large"
          label="Formatação condicional"
          text="Condicional"
          icon={<Icon name="conditionalLarge" />}
          onClosed={onLeave}
          items={menuOf(t.ruleCompare, t.ruleText, t.ruleTop, t.ruleAverage, t.ruleDuplicate, t.ruleBlank, t.ruleFormula, "separator", t.ruleScale, t.ruleBar, "separator", t.rules, t.clearRules, t.clearSheetRules)}
        />
      </Group>
      <Group label="Células">
        <Rows>
          <MenuButton label="Inserir células" text="Inserir" icon={<Icon name="insertRow" />} onClosed={onLeave} items={menuOf(t.insertRows, t.insertColumns, ...(actions.table ? (["separator", t.tableRow, t.tableColumn] as const) : []))} />
          <MenuButton label="Excluir células" text="Excluir" icon={<Icon name="deleteRow" />} onClosed={onLeave} items={menuOf(t.deleteRows, t.deleteColumns, ...(actions.table ? (["separator", t.deleteTableRow, t.deleteTableColumn] as const) : []))} />
        </Rows>
        <Rows>
          <MenuButton label="Tamanho das linhas e colunas" text="Tamanho" icon={<Icon name="columnWidth" />} onClosed={onLeave} items={menuOf(t.rowHeight, t.fitRows, "separator", t.columnWidth, t.fitColumns)} />
          <MenuButton label="Ocultar e reexibir" text="Ocultar" icon={<Icon name="hide" />} onClosed={onLeave} items={menuOf(t.hideRows, t.hideColumns, "separator", t.showRows, t.showColumns)} />
        </Rows>
      </Group>
      <Group label="Edição">
        <Rows>
          <Row>
            <CommandButton tool={t.sum} named />
            <MenuButton label="Outros cálculos" onClosed={onLeave} items={menuOf(t.sum, t.average, t.count, t.max, t.min)} />
          </Row>
          <MenuButton label="Preencher" text="Preencher" icon={<Icon name="fillDown" />} onClosed={onLeave} items={menuOf(t.fillDown, t.fillRight, t.fillUp, t.fillLeft)} />
        </Rows>
        <Rows>
          <MenuButton label="Classificar e filtrar" text="Classificar" icon={<Icon name="sortAscending" />} onClosed={onLeave} items={menuOf(t.sortAscending, t.sortDescending, t.sortCustom, "separator", t.filter, t.filterByValue, t.clearFilter)} />
          <MenuButton label="Limpar" text="Limpar" icon={<Icon name="eraser" />} onClosed={onLeave} items={menuOf(t.clearAll, t.clearStyles, t.clearContents)} />
        </Rows>
        <div className="tool-rows find-tools">
          <CommandButton tool={t.find} named />
          <CommandButton tool={t.replace} named />
        </div>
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
