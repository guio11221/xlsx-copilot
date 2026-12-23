import { Checkmark16Regular, Dismiss16Regular, MathFormula16Regular } from "@fluentui/react-icons";
import { useState, type ReactNode } from "react";

interface FormulaBarProps {
  /** Endereço da seleção, mostrado na caixa de nome. */
  address: string;
  editing: boolean;
  onGoTo: (text: string) => boolean;
  onCancel: () => void;
  onConfirm: () => void;
  onInsertFunction: () => void;
  onLeave: () => void;
  children: ReactNode;
}

/** Caixa de nome e campo da fórmula. */
export function FormulaBar({ address, editing, onGoTo, onCancel, onConfirm, onInsertFunction, onLeave, children }: FormulaBarProps) {
  const [draft, setDraft] = useState<string | null>(null);
  const keepFocus = (event: React.PointerEvent) => event.preventDefault();
  return (
    <div className="formula-bar">
      <input
        className="name-box"
        aria-label="Caixa de nome"
        title="Digite um endereço, como B20 ou A1:C10, para ir até ele"
        value={draft ?? address}
        onFocus={(event) => event.target.select()}
        onChange={(event) => setDraft(event.target.value)}
        onBlur={() => setDraft(null)}
        onKeyDown={(event) => {
          if (event.key === "Enter" && !onGoTo(draft ?? address)) return event.currentTarget.select();
          if (event.key !== "Enter" && event.key !== "Escape") return;
          setDraft(null);
          onLeave();
        }}
        spellCheck={false}
      />
      <div className="formula-actions">
        <button type="button" className="icon-button" aria-label="Cancelar" title="Cancelar (Esc)" disabled={!editing} onPointerDown={keepFocus} onClick={onCancel}>
          <Dismiss16Regular />
        </button>
        <button type="button" className="icon-button" aria-label="Confirmar" title="Confirmar (Enter)" disabled={!editing} onPointerDown={keepFocus} onClick={onConfirm}>
          <Checkmark16Regular />
        </button>
        <button type="button" className="icon-button" aria-label="Inserir função" title="Inserir função" onPointerDown={keepFocus} onClick={onInsertFunction}>
          <MathFormula16Regular />
        </button>
      </div>
      {children}
    </div>
  );
}
