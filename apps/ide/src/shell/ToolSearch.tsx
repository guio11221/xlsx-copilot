import { useMemo, useRef, useState, type Ref } from "react";
import { Icon } from "../icons/Icon.tsx";
import { searchTools, type Tool } from "./tools.ts";

const MAX_RESULTS = 9;

interface ToolSearchProps {
  places: readonly [string, Record<string, Tool>][];
  inputRef: Ref<HTMLInputElement>;
  /** Devolve o teclado à planilha. */
  onLeave: () => void;
}

/** Campo da barra de título que acha qualquer comando pelo nome e o executa. */
export function ToolSearch({ places, inputRef, onLeave }: ToolSearchProps) {
  const [text, setText] = useState("");
  const [highlighted, setHighlighted] = useState(0);
  const box = useRef<HTMLDivElement>(null);
  const found = useMemo(() => searchTools(places, text).slice(0, MAX_RESULTS), [places, text]);
  const current = Math.min(highlighted, found.length - 1);

  const run = (tool: Tool) => {
    if (tool.disabled) return;
    const anchor = box.current!.getBoundingClientRect();
    setText("");
    onLeave();
    tool.run(anchor);
  };

  return (
    <div className="tool-search" ref={box}>
      <Icon name="searchSmall" />
      <input
        ref={inputRef}
        type="text"
        role="combobox"
        aria-label="Pesquisar ferramentas"
        aria-expanded={text.trim() !== ""}
        aria-controls="tool-results"
        aria-activedescendant={found[current] && `tool-${found[current].id}`}
        placeholder="Pesquisar ferramentas (Alt+Q)"
        spellCheck={false}
        value={text}
        onChange={(event) => {
          setText(event.target.value);
          setHighlighted(0);
        }}
        onBlur={() => setText("")}
        onKeyDown={(event) => {
          event.stopPropagation();
          if (event.key === "Escape") onLeave();
          else if (event.key === "Enter" && found[current]) run(found[current].tool);
          else if (event.key === "ArrowDown" || event.key === "ArrowUp") setHighlighted((current + (event.key === "ArrowDown" ? 1 : -1) + found.length) % Math.max(found.length, 1));
          else return;
          event.preventDefault();
        }}
      />
      {text.trim() !== "" && (
        <ul id="tool-results" role="listbox" className="tool-results">
          {found.map(({ id, place, tool }, index) => (
            <li
              key={id}
              id={`tool-${id}`}
              role="option"
              aria-selected={index === current}
              aria-disabled={tool.disabled}
              onPointerEnter={() => setHighlighted(index)}
              onPointerDown={(event) => event.preventDefault()}
              onClick={() => run(tool)}
            >
              <span className="menu-icon">{tool.icon && <Icon name={tool.icon} />}</span>
              <span className="tool-name">{tool.label}</span>
              <small>{tool.shortcut ?? place}</small>
            </li>
          ))}
          {found.length === 0 && <li className="hint">Nenhuma ferramenta com esse nome.</li>}
        </ul>
      )}
    </div>
  );
}
