import { FUNCTIONS, type FunctionName } from "@xlsx-copilot/core";
import { useLayoutEffect, useRef, useState } from "react";
import { functionAt } from "./references.ts";

interface FormulaHelpProps {
  text: string;
  caret: number;
  error: string | null;
  suggestions: readonly FunctionName[];
  highlighted: number;
  onPick: (name: FunctionName) => void;
  /** Campo sob o qual a ajuda aparece. */
  anchor: () => HTMLElement | null;
}

/** Balão sob a fórmula: funções que completam o que foi digitado, argumentos ou o erro. */
export function FormulaHelp({ text, caret, error, suggestions, highlighted, onPick, anchor }: FormulaHelpProps) {
  const popup = useRef<HTMLDivElement>(null);
  const [place, setPlace] = useState<{ left: number; top: number } | null>(null);
  const call = suggestions.length === 0 ? functionAt(text, caret) : null;

  useLayoutEffect(() => {
    const field = anchor()?.getBoundingClientRect();
    const size = popup.current?.getBoundingClientRect();
    if (!field || !size) return;
    const below = field.bottom + 4;
    // Perto do rodapé, abre para cima.
    const top = below + size.height > window.innerHeight - 8 ? field.top - size.height - 4 : below;
    const left = Math.max(Math.min(field.left, window.innerWidth - size.width - 8), 8);
    setPlace((current) => (current?.left === left && current.top === top ? current : { left, top }));
  }, [anchor, text, caret, error, suggestions.length]);

  if (!error && !call && suggestions.length === 0) return null;
  const chosen = suggestions[highlighted];
  return (
    <div ref={popup} className="formula-help" style={place ?? { visibility: "hidden" }} onPointerDown={(event) => event.preventDefault()}>
      {error && <p className="error" role="alert">{error}</p>}
      {!error && call && <Signature {...call} />}
      {!error && suggestions.length > 0 && (
        <>
          <ul role="listbox" aria-label="Funções">
            {suggestions.map((name, index) => (
              <li
                key={name}
                role="option"
                aria-selected={index === highlighted}
                ref={index === highlighted ? (element) => element?.scrollIntoView({ block: "nearest" }) : null}
                onPointerDown={(event) => {
                  event.preventDefault();
                  onPick(name);
                }}
              >
                {FUNCTIONS[name].portuguese}
              </li>
            ))}
          </ul>
          {chosen && <p className="description">{FUNCTIONS[chosen].description}</p>}
        </>
      )}
    </div>
  );
}

function Signature({ name, argument }: { name: FunctionName; argument: number }) {
  const { portuguese, usage } = FUNCTIONS[name];
  const args = usage.split("; ");
  // Em funções como SOMA, todo argumento além dos listados cai nas reticências.
  const current = Math.min(argument, args.length - 1);
  return (
    <p className="signature">
      {portuguese}(
      {args.map((arg, index) => (
        <span key={index}>
          {index > 0 && "; "}
          {index === current ? <strong>{arg}</strong> : arg}
        </span>
      ))}
      )
    </p>
  );
}
