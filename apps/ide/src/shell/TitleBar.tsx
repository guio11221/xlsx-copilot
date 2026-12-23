import { ArrowRedo20Regular, ArrowUndo20Regular, Save20Regular } from "@fluentui/react-icons";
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
        <ToolButton label="Salvar" shortcut="Ctrl+S" icon={<Save20Regular />} onClick={onSave} />
        <ToolButton label="Desfazer" shortcut="Ctrl+Z" icon={<ArrowUndo20Regular />} disabled={!canUndo} onClick={onUndo} />
        <ToolButton label="Refazer" shortcut="Ctrl+Y" icon={<ArrowRedo20Regular />} disabled={!canRedo} onClick={onRedo} />
      </div>
      <p className="document-name">
        {name}
        <span>{unsaved ? "Não salvo" : "xlsx-copilot"}</span>
      </p>
    </header>
  );
}
