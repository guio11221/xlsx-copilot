import {
  ClipboardPaste20Regular, Copy20Regular, Cut20Regular, Delete20Regular, PanelRight20Regular, TableAdd20Regular, TableDeleteColumn20Regular,
  TableDeleteRow20Regular, TableInsertColumn20Regular, TableInsertRow20Regular, TextSortAscending20Regular, TextSortDescending20Regular,
} from "@fluentui/react-icons";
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
    { label: "Inserir linhas", icon: <TableInsertRow20Regular />, shortcut: whole ? "Ctrl++" : undefined, onSelect: () => actions.insertLines("row") },
    { label: "Excluir linhas", icon: <TableDeleteRow20Regular />, shortcut: whole ? "Ctrl+-" : undefined, onSelect: () => actions.deleteLines("row") },
  ];
  const columns: MenuItem[] = [
    { label: "Inserir colunas", icon: <TableInsertColumn20Regular />, shortcut: whole ? "Ctrl++" : undefined, onSelect: () => actions.insertLines("col") },
    { label: "Excluir colunas", icon: <TableDeleteColumn20Regular />, shortcut: whole ? "Ctrl+-" : undefined, onSelect: () => actions.deleteLines("col") },
  ];
  const table: MenuItem[] = actions.table
    ? [
        { label: "Classificar em ordem crescente", icon: <TextSortAscending20Regular />, onSelect: () => actions.sortTable(false) },
        { label: "Classificar em ordem decrescente", icon: <TextSortDescending20Regular />, onSelect: () => actions.sortTable(true) },
        { label: "Propriedades da coluna", icon: <PanelRight20Regular />, onSelect: onProperties },
      ]
    : [{ label: "Transformar em tabela", icon: <TableAdd20Regular />, shortcut: "Ctrl+T", onSelect: actions.createTable }];
  return (
    <Menu
      anchor={anchor}
      onClose={onClose}
      items={[
        { label: "Recortar", icon: <Cut20Regular />, shortcut: "Ctrl+X", onSelect: () => onEdit("cut") },
        { label: "Copiar", icon: <Copy20Regular />, shortcut: "Ctrl+C", onSelect: () => onEdit("copy") },
        { label: "Colar", icon: <ClipboardPaste20Regular />, shortcut: "Ctrl+V", onSelect: () => onEdit("paste") },
        "separator",
        ...(whole === "col" ? [] : rows),
        ...(whole === "row" ? [] : columns),
        { label: "Limpar conteúdo", icon: <Delete20Regular />, shortcut: "Delete", onSelect: actions.clearContents },
        "separator",
        ...table,
      ]}
    />
  );
}
