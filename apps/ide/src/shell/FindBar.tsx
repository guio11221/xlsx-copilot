import { ArrowDown16Regular, ArrowUp16Regular, Dismiss16Regular } from "@fluentui/react-icons";
import { useState } from "react";

interface FindBarProps {
  /** Vai até o próximo resultado e devolve qual é, de quantos. */
  onFind: (text: string, direction: 1 | -1) => { index: number; total: number };
  onClose: () => void;
}

/** Localizar na aba, sem cobrir a planilha. */
export function FindBar({ onFind, onClose }: FindBarProps) {
  const [text, setText] = useState("");
  const [result, setResult] = useState<{ index: number; total: number } | null>(null);
  const find = (direction: 1 | -1) => setResult(text ? onFind(text, direction) : null);
  return (
    <div className="find-bar" role="search">
      <input
        aria-label="Localizar"
        placeholder="Localizar nesta aba"
        autoFocus
        value={text}
        onChange={(event) => {
          setText(event.target.value);
          setResult(null);
        }}
        onKeyDown={(event) => {
          if (event.key === "Enter") find(event.shiftKey ? -1 : 1);
          if (event.key === "Escape") onClose();
        }}
      />
      <span role="status">{result && (result.total === 0 ? "Nenhum resultado" : `${result.index} de ${result.total}`)}</span>
      <button type="button" className="icon-button" aria-label="Anterior" title="Anterior (Shift+Enter)" onClick={() => find(-1)}>
        <ArrowUp16Regular />
      </button>
      <button type="button" className="icon-button" aria-label="Próximo" title="Próximo (Enter)" onClick={() => find(1)}>
        <ArrowDown16Regular />
      </button>
      <button type="button" className="icon-button" aria-label="Fechar" onClick={onClose}>
        <Dismiss16Regular />
      </button>
    </div>
  );
}
