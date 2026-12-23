import { Icon } from "../icons/Icon.tsx";
import { ToolButton } from "./controls.tsx";

interface TitleBarProps {
  name: string;
  unsaved: boolean;
  canUndo: boolean;
  canRedo: boolean;
  onSave: () => void;
  onUndo: () => void;
  onRedo: () => void;
}

/** Barra de título da janela, com os comandos mais usados. Arrastá-la move a janela. */
export function TitleBar({ name, unsaved, canUndo, canRedo, onSave, onUndo, onRedo }: TitleBarProps) {
  return (
    <header className="title-bar">
      <div className="quick-access" role="toolbar" aria-label="Acesso rápido">
        <ToolButton label="Salvar" shortcut="Ctrl+S" icon={<Icon name="save" />} onClick={onSave} />
        <ToolButton label="Desfazer" shortcut="Ctrl+Z" icon={<Icon name="undo" />} disabled={!canUndo} onClick={onUndo} />
        <ToolButton label="Refazer" shortcut="Ctrl+Y" icon={<Icon name="redo" />} disabled={!canRedo} onClick={onRedo} />
      </div>
      <p className="document-name">
        {name}
        <span>{unsaved ? "Não salvo" : "xlsx-copilot"}</span>
      </p>
    </header>
  );
}
