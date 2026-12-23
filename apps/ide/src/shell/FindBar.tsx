import { ArrowDown16Regular, ArrowUp16Regular, ChevronDown16Regular, ChevronRight16Regular, Dismiss16Regular, TextCaseTitle16Regular } from "@fluentui/react-icons";
import { useState, type KeyboardEvent } from "react";
import type { SearchQuery } from "../document/search.ts";

/** Qual resultado está selecionado, de quantos. */
export interface FindResult {
  index: number;
  total: number;
}

interface FindBarProps {
  /** Mostra também a linha de substituir. */
  replaces: boolean;
  onReplaces: (replaces: boolean) => void;
  /** Vai até o próximo resultado. */
  onFind: (query: SearchQuery, direction: 1 | -1, onlyEditable: boolean) => FindResult;
  /** Troca na célula selecionada, se ela tiver o texto, e segue para a próxima. */
  onReplace: (query: SearchQuery, replacement: string) => FindResult;
  onReplaceAll: (query: SearchQuery, replacement: string) => void;
  onClose: () => void;
}

/** Localizar e substituir na aba, sem cobrir a planilha. */
export function FindBar({ replaces, onReplaces, onFind, onReplace, onReplaceAll, onClose }: FindBarProps) {
  const [query, setQuery] = useState<SearchQuery>({ text: "", matchCase: false, wholeCell: false });
  const [replacement, setReplacement] = useState("");
  const [result, setResult] = useState<FindResult | null>(null);
  const change = (next: Partial<SearchQuery>) => {
    setQuery({ ...query, ...next });
    setResult(null);
  };
  const find = (direction: 1 | -1) => setResult(query.text ? onFind(query, direction, replaces) : null);
  const onKeyDown = (enter: (event: KeyboardEvent) => void) => (event: KeyboardEvent) => {
    if (event.key === "Enter") enter(event);
    if (event.key === "Escape") onClose();
  };
  return (
    <div className="find-bar" role="search">
      <button
        type="button"
        className="icon-button toggle"
        aria-expanded={replaces}
        aria-label={replaces ? "Esconder substituir" : "Mostrar substituir"}
        title={replaces ? "Esconder substituir" : "Mostrar substituir (Ctrl+H)"}
        onClick={() => onReplaces(!replaces)}
      >
        {replaces ? <ChevronDown16Regular /> : <ChevronRight16Regular />}
      </button>
      <div>
        <div className="find-row">
          <input
            aria-label="Localizar"
            placeholder="Localizar nesta aba"
            autoFocus
            value={query.text}
            onChange={(event) => change({ text: event.target.value })}
            onKeyDown={onKeyDown((event) => find(event.shiftKey ? -1 : 1))}
          />
          <button type="button" className="icon-button" aria-pressed={query.matchCase} aria-label="Diferenciar maiúsculas" title="Diferenciar maiúsculas" onClick={() => change({ matchCase: !query.matchCase })}>
            <TextCaseTitle16Regular />
          </button>
          <button type="button" className="icon-button" aria-pressed={query.wholeCell} aria-label="Célula inteira" title="Só células com exatamente este texto" onClick={() => change({ wholeCell: !query.wholeCell })}>
            [ab]
          </button>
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
        {replaces && (
          <div className="find-row">
            <input
              aria-label="Substituir por"
              placeholder="Substituir por"
              value={replacement}
              onChange={(event) => setReplacement(event.target.value)}
              onKeyDown={onKeyDown(() => query.text && setResult(onReplace(query, replacement)))}
            />
            <button type="button" disabled={!query.text} onClick={() => setResult(onReplace(query, replacement))}>
              Substituir
            </button>
            <button
              type="button"
              disabled={!query.text}
              onClick={() => {
                onReplaceAll(query, replacement);
                setResult(null);
              }}
            >
              Substituir tudo
            </button>
          </div>
        )}
      </div>
    </div>
  );
}
