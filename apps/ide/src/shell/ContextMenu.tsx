import { menuOf } from "./controls.tsx";
import { Menu, type Anchor } from "./Menu.tsx";
import type { Tools } from "./tools.ts";

interface ContextMenuProps {
  anchor: Anchor;
  tools: Tools;
  /** Linhas ou colunas inteiras selecionadas pelos cabeçalhos. */
  whole: "row" | "col" | null;
  isTable: boolean;
  onClose: () => void;
}

/** Menu do botão direito sobre a planilha. Sobre um cabeçalho, só o que vale para linhas ou colunas inteiras. */
export function ContextMenu({ anchor, tools: t, whole, isTable, onClose }: ContextMenuProps) {
  const special = t.pasteValues.disabled ? [] : [t.pasteValues, t.pasteFormulas, t.pasteLooks, t.pasteTransposed];
  const lines = {
    row: [t.insertRows, t.deleteRows, "separator", t.rowHeight, t.fitRows, t.hideRows, t.showRows] as const,
    col: [t.insertColumns, t.deleteColumns, "separator", t.columnWidth, t.fitColumns, t.hideColumns, t.showColumns] as const,
  };
  const data = [t.filterByValue, t.sortAscending, t.sortDescending, ...(!isTable ? [t.createTable] : t.panel.pressed ? [] : [{ ...t.panel, label: "Propriedades da coluna" }])] as const;
  return (
    <Menu
      anchor={anchor}
      onClose={onClose}
      items={menuOf(
        t.cut,
        t.copy,
        t.paste,
        ...special,
        "separator",
        ...(whole ? lines[whole] : [t.insertRows, t.insertColumns, t.deleteRows, t.deleteColumns]),
        "separator",
        t.clearContents,
        ...(whole ? [] : (["separator", ...data] as const)),
      )}
    />
  );
}
