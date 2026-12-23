import { useLayoutEffect, useRef } from "react";

export interface Loading {
  fileName: string;
  step: string;
  /** Parte já feita, de 0 a 1. `null` enquanto não dá para saber. */
  done: number | null;
  /** Ausente quando já não dá mais para voltar atrás. */
  cancel?: () => void;
}

/** Mostra em que ponto está a abertura de um arquivo. Só aparece se ela demorar um pouco. */
export function LoadingDialog({ fileName, step, done, cancel }: Loading) {
  const element = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => {
    const dialog = element.current!;
    dialog.showModal();
    return () => dialog.close();
  }, []);

  return (
    <dialog
      ref={element}
      className="dialog loading"
      aria-label={`Abrindo ${fileName}`}
      tabIndex={-1}
      onKeyDown={(event) => event.stopPropagation()}
      onCancel={(event) => {
        event.preventDefault();
        cancel?.();
      }}
    >
      <h2>Abrindo {fileName}</h2>
      <progress aria-label={step} {...(done !== null && { value: done })} />
      <footer>
        <span role="status">{step}</span>
        <button type="button" disabled={!cancel} onClick={cancel}>
          Cancelar
        </button>
      </footer>
    </dialog>
  );
}
