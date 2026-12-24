import { useLayoutEffect, useRef, type CSSProperties } from "react";

export interface Loading {
  /** @example "Abrindo Vendas.xlsx" */
  title: string;
  step: string;
  /** Parte já feita, de 0 a 1. `null` enquanto não dá para saber. */
  done: number | null;
  /** Ausente quando já não dá mais para voltar atrás. */
  cancel?: () => void;
}

const ROWS = 4;
const CELLS = Array.from({ length: ROWS * 28 }, (_, index) => index);

/** Mostra em que ponto está a abertura ou a gravação de um arquivo. Só aparece se ela demorar um pouco. */
export function LoadingDialog({ title, step, done, cancel }: Loading) {
  const element = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => {
    const dialog = element.current!;
    dialog.showModal();
    return () => dialog.close();
  }, []);
  const filled = Math.round((done ?? 0) * CELLS.length);

  return (
    <dialog
      ref={element}
      className="dialog loading"
      aria-label={title}
      tabIndex={-1}
      onKeyDown={(event) => event.stopPropagation()}
      onCancel={(event) => {
        event.preventDefault();
        cancel?.();
      }}
    >
      <h2>{title}</h2>
      <div className={done === null ? "loading-cells unknown" : "loading-cells"} role="progressbar" aria-label={step} {...(done !== null && { "aria-valuenow": Math.round(done * 100) })}>
        {CELLS.map((index) => (
          <i
            key={index}
            className={done === null ? undefined : index < filled ? "on" : index < filled + ROWS ? "next" : undefined}
            style={{ "--at": Math.floor(index / ROWS) + (index % ROWS) } as CSSProperties}
          />
        ))}
      </div>
      <footer>
        <span role="status">{step}</span>
        {done !== null && <output>{Math.round(done * 100)}%</output>}
        {cancel && (
          <button type="button" onClick={cancel}>
            Cancelar
          </button>
        )}
      </footer>
    </dialog>
  );
}
