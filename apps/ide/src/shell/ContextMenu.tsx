import { Icon } from "../icons/Icon.tsx";
import type { SheetActions } from "../sheet-actions.ts";
import { Menu, type Anchor, type MenuItem } from "./Menu.tsx";

interface ContextMenuProps {
  anchor: Anchor;
  actions: SheetActions;
  /** Linhas ou colunas inteiras selecionadas pelos cabeçalhos. */
  whole: "row" | "col" | null;
  onEdit: (action: "cut" | "copy" | "paste") => void;
  onProperties: () => void;
  onClose: () => void;
}

/** Menu do botão direito sobre a planilha. */
export function ContextMenu({ anchor, actions, whole, onEdit, onProperties, onClose }: ContextMenuProps) {
  const rows: MenuItem[] = [
    { label: "Inserir linhas", icon: <Icon name="insertRow" />, shortcut: whole ? "Ctrl++" : undefined, onSelect: () => actions.insertLines("row") },
    { label: "Excluir linhas", icon: <Icon name="deleteRow" />, shortcut: whole ? "Ctrl+-" : undefined, onSelect: () => actions.deleteLines("row") },
  ];
  const columns: MenuItem[] = [
    { label: "Inserir colunas", icon: <Icon name="insertColumn" />, shortcut: whole ? "Ctrl++" : undefined, onSelect: () => actions.insertLines("col") },
    { label: "Excluir colunas", icon: <Icon name="deleteColumn" />, shortcut: whole ? "Ctrl+-" : undefined, onSelect: () => actions.deleteLines("col") },
  ];
  const table: MenuItem[] = actions.table
    ? [
        { label: "Propriedades da coluna", icon: <Icon name="panel" />, onSelect: onProperties },
      ]
    : [{ label: "Transformar em tabela", icon: <Icon name="addTable" />, shortcut: "Ctrl+T", onSelect: actions.createTable }];
  return (
    <Menu
      anchor={anchor}
      onClose={onClose}
      items={[
        { label: "Recortar", icon: <Icon name="cut" />, shortcut: "Ctrl+X", onSelect: () => onEdit("cut") },
        { label: "Copiar", icon: <Icon name="copy" />, shortcut: "Ctrl+C", onSelect: () => onEdit("copy") },
        { label: "Colar", icon: <Icon name="paste" />, shortcut: "Ctrl+V", onSelect: () => onEdit("paste") },
        "separator",
        ...(whole === "col" ? [] : rows),
        ...(whole === "row" ? [] : columns),
        { label: "Limpar conteúdo", icon: <Icon name="trash" />, shortcut: "Delete", onSelect: actions.clearContents },
        "separator",
        { label: "Classificar em ordem crescente", icon: <Icon name="sortAscending" />, onSelect: () => actions.sort(false) },
        { label: "Classificar em ordem decrescente", icon: <Icon name="sortDescending" />, onSelect: () => actions.sort(true) },
        ...table,
      ]}
    />
  );
}
