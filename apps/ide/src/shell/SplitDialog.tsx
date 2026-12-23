import { columnLetter } from "@xlsx-copilot/core";
import { useMemo, useState } from "react";
import { guessSeparator, splitTexts } from "../document/text-tools.ts";
import { Dialog } from "./Dialog.tsx";

const SEPARATORS = { ";": "Ponto e vírgula", ",": "Vírgula", " ": "Espaço", "|": "Barra vertical", "\t": "Tabulação" } as const;
const PREVIEW_ROWS = 6;

interface SplitDialogProps {
  texts: readonly string[];
  /** A coluna de onde o texto sai. */
  col: number;
  /** Diz se a divisão cobriria células com conteúdo. */
  overwrites: (parts: readonly (readonly string[])[]) => boolean;
  onSplit: (separator: string) => void;
  onClose: () => void;
}

/** Divide o texto de uma coluna em várias, mostrando antes como vai ficar. */
export function SplitDialog({ texts, col, overwrites, onSplit, onClose }: SplitDialogProps) {
  const [separator, setSeparator] = useState(() => guessSeparator(texts));
  const [isOther, setOther] = useState(false);
  const parts = useMemo(() => splitTexts(texts, separator), [texts, separator]);
  const width = parts[0]?.length ?? 1;
  const canSplit = width > 1;

  return (
    <Dialog
      title="Dividir o texto em colunas"
      className="split-dialog"
      onClose={onClose}
      onSubmit={() => {
        if (!canSplit) return;
        onClose();
        onSplit(separator);
      }}
      footer={
        <>
          <button type="submit" className="primary" disabled={!canSplit}>Dividir</button>
          <button type="button" onClick={onClose}>Cancelar</button>
        </>
      }
    >
      <fieldset>
        <legend>O que separa uma parte da outra?</legend>
        {Object.entries(SEPARATORS).map(([value, label]) => (
          <label key={value}>
            <input
              type="radio"
              name="separator"
              checked={!isOther && separator === value}
              onChange={() => {
                setOther(false);
                setSeparator(value);
              }}
            />
            {label}
          </label>
        ))}
        <label>
          <input
            type="radio"
            name="separator"
            checked={isOther}
            onChange={() => {
              setOther(true);
              setSeparator("");
            }}
          />
          Outro
          <input type="text" aria-label="Outro separador" className="other" maxLength={10} disabled={!isOther} value={isOther ? separator : ""} onChange={(event) => setSeparator(event.target.value)} />
        </label>
      </fieldset>
      <div className="split-preview">
        <table>
          <thead>
            <tr>
              {parts[0]!.slice(0, 12).map((_, index) => <th key={index}>{columnLetter(col + index)}</th>)}
            </tr>
          </thead>
          <tbody>
            {parts.slice(0, PREVIEW_ROWS).map((row, index) => (
              <tr key={index}>{row.slice(0, 12).map((text, at) => <td key={at}>{text}</td>)}</tr>
            ))}
          </tbody>
        </table>
      </div>
      <p className={canSplit && overwrites(parts) ? "error" : "hint"}>
        {!canSplit
          ? "Este separador não aparece no texto selecionado."
          : overwrites(parts)
            ? `As colunas ${columnLetter(col + 1)} a ${columnLetter(col + width - 1)} já têm conteúdo, que será substituído.`
            : `${texts.length.toLocaleString("pt-BR")} ${texts.length === 1 ? "linha" : "linhas"}, em ${width} colunas.`}
      </p>
    </Dialog>
  );
}
