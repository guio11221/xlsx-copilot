import { formatToPortuguese, formatValue, momentParts, readPortugueseFormat, type CompiledCell, type NumericFormat } from "@xlsx-copilot/core";
import { useId, useState } from "react";
import { codeOfFormat, FORMAT_CODES } from "../editing/number-formats.ts";
import { Field } from "../inspector/fields.tsx";
import { Popover, type Anchor } from "./Menu.tsx";

interface FormatPickerProps {
  anchor: Anchor;
  /** A célula ativa, que serve de exemplo. */
  cell: CompiledCell | undefined;
  onApply: (format: NumericFormat | null) => void;
  onClose: () => void;
}

const DAY_MS = 86_400_000;
/** Agora, como o número de dias que o Excel usa. */
const currentMoment = (): number => 25_569 + (Date.now() - new Date().getTimezoneOffset() * 60_000) / DAY_MS;

/** Painel para escolher ou escrever um código de formato, com a prévia do valor da célula. */
export function FormatPicker({ anchor, cell, onApply, onClose }: FormatPickerProps) {
  const [text, setText] = useState(() => formatToPortuguese(codeOfFormat(cell?.format)));
  const [now] = useState(currentMoment);
  const resultId = useId();
  const read = readPortugueseFormat(text);
  const value = typeof cell?.value === "number" ? cell.value : null;
  const isMoment = momentParts(cell?.format) !== null;
  const sampleFor = (moment: boolean): number => (value !== null && moment === isMoment ? value : moment ? now : 1234.5);
  const codeFormat: NumericFormat | null = "code" in read ? { type: "custom", code: read.code } : null;
  const preview = codeFormat && formatValue(value ?? (typeof cell?.value === "string" ? cell.value : sampleFor(momentParts(codeFormat) !== null)), codeFormat.code);

  const apply = (code: string) => {
    onApply(code === "General" ? null : { type: "custom", code });
    onClose();
  };

  return (
    <Popover anchor={anchor} onClose={onClose} className="format-picker">
      <form
        onSubmit={(event) => {
          event.preventDefault();
          if ("code" in read) apply(read.code);
        }}
      >
        <Field label="Código do formato">
          {(props) => (
            <input {...props} aria-invalid={"error" in read} aria-describedby={resultId} type="text" className="code" value={text} autoFocus onFocus={(event) => event.target.select()} onChange={(event) => setText(event.target.value)} spellCheck={false} />
          )}
        </Field>
        {/* O erro fica no lugar da prévia: um texto a mais empurraria a lista no meio de um clique duplo. */}
        <p id={resultId} className="format-preview">
          {"error" in read ? (
            <span className="error">{read.error}</span>
          ) : (
            <>
              <span>Prévia</span>
              <output style={preview?.color ? { color: preview.color } : undefined}>{preview?.text}</output>
            </>
          )}
        </p>
        <div className="format-list" role="listbox" aria-label="Códigos prontos" tabIndex={-1}>
          {FORMAT_CODES.map(({ label, isMoment: forMoments = false, codes }) => (
            <div key={label} role="group" aria-label={label}>
              <h4>{label}</h4>
              {codes.map((code) => {
                const shown = formatToPortuguese(code);
                return (
                  <button key={code} type="button" role="option" aria-selected={shown === text} onClick={() => setText(shown)} onDoubleClick={() => apply(code)}>
                    <span className="code">{shown}</span>
                    <span>{formatValue(sampleFor(forMoments), code).text}</span>
                  </button>
                );
              })}
            </div>
          ))}
        </div>
        <div className="format-actions">
          <button type="button" onClick={onClose}>Cancelar</button>
          <button type="submit" className="primary" disabled={"error" in read}>Aplicar</button>
        </div>
      </form>
    </Popover>
  );
}
