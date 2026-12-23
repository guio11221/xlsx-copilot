import { useId, useRef, useState, type ReactNode } from "react";

interface FieldProps {
  label: string;
  error?: string | undefined;
  hint?: string;
  children: (props: { id: string; "aria-invalid": boolean; "aria-describedby": string | undefined }) => ReactNode;
}

/** Rótulo, campo e mensagem de erro, ligados entre si para leitores de tela. */
export function Field({ label, error, hint, children }: FieldProps) {
  const id = useId();
  const noteId = `${id}-note`;
  const note = error ?? hint;
  return (
    <div className="field">
      <label htmlFor={id}>{label}</label>
      {children({ id, "aria-invalid": error !== undefined, "aria-describedby": note ? noteId : undefined })}
      {note && (
        <p id={noteId} className={error ? "error" : "hint"}>
          {note}
        </p>
      )}
    </div>
  );
}

let editSession = 0;

/**
 * Chave para juntar a digitação em um passo só do desfazer. Muda a cada vez
 * que o campo recebe o foco, para duas visitas ao mesmo campo não se misturarem.
 */
export function useMergeKey() {
  const key = useRef("");
  return {
    begin: () => {
      key.current = `campo-${++editSession}`;
    },
    current: () => key.current,
  };
}

interface TextFieldProps {
  label: string;
  value: string;
  error?: string | undefined;
  onChange: (value: string, mergeKey: string) => void;
}

/** Campo de texto que atualiza o documento a cada letra. */
export function TextField({ label, value, error, onChange }: TextFieldProps) {
  const merge = useMergeKey();
  return (
    <Field label={label} error={error}>
      {(props) => (
        <input
          {...props}
          type="text"
          value={value}
          onFocus={merge.begin}
          onChange={(event) => onChange(event.target.value, merge.current())}
        />
      )}
    </Field>
  );
}

interface DraftFieldProps {
  label: string;
  value: string;
  error?: string | undefined;
  /** Devolve a mensagem de erro do texto, ou `undefined` se ele puder ser gravado. */
  validate: (text: string) => string | undefined;
  normalize?: (text: string) => string;
  onCommit: (value: string) => void;
}

/**
 * Campo que só grava ao sair dele ou com Enter, e se o texto for válido. Serve
 * para valores que, pela metade, já significam outra coisa: ao digitar "B12",
 * o bloco passaria antes por "B1".
 */
export function DraftField({ label, value, error, validate, normalize = (text) => text, onCommit }: DraftFieldProps) {
  const [draft, setDraft] = useState<string | null>(null);
  const invalid = draft === null ? undefined : validate(normalize(draft));

  const commit = () => {
    if (draft !== null && !invalid && normalize(draft) !== value) onCommit(normalize(draft));
    setDraft(null);
  };

  return (
    <Field label={label} error={invalid ?? (draft === null ? error : undefined)}>
      {(props) => (
        <input
          {...props}
          type="text"
          className="code"
          value={draft ?? value}
          onChange={(event) => setDraft(event.target.value)}
          onBlur={commit}
          onKeyDown={(event) => {
            if (event.key === "Enter") commit();
            if (event.key === "Escape") setDraft(null);
          }}
          spellCheck={false}
        />
      )}
    </Field>
  );
}
