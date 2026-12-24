import { useId, useLayoutEffect, useRef, type ReactNode } from "react";

interface DialogProps {
  title: string;
  className?: string;
  /** Esc, ou o botão de cancelar de quem a usa. */
  onClose: () => void;
  /** Enter ou o botão principal. */
  onSubmit?: () => void;
  /** Os botões, com o principal primeiro, como no Windows. */
  footer: ReactNode;
  children: ReactNode;
}

/**
 * Janela que pede uma resposta antes de continuar. O elemento `dialog` já
 * impede o foco de sair dela e a põe acima de tudo, inclusive da tela inicial.
 */
export function Dialog({ title, className = "", onClose, onSubmit, footer, children }: DialogProps) {
  const element = useRef<HTMLDialogElement>(null);
  const titleId = useId();

  useLayoutEffect(() => {
    const dialog = element.current!;
    dialog.showModal();
    // O navegador foca o primeiro campo, que nem sempre é o que falta preencher.
    dialog.querySelector<HTMLElement>("[data-focus]")?.focus();
    return () => dialog.close();
  }, []);

  return (
    <dialog
      ref={element}
      className={`dialog ${className}`}
      aria-labelledby={titleId}
      onCancel={(event) => {
        // Quem fecha é o componente que a mostrou. Fechar aqui deixaria os dois em desacordo.
        event.preventDefault();
        onClose();
      }}
      // As teclas daqui não são atalhos da planilha.
      onKeyDown={(event) => {
        event.stopPropagation();
        // Uma lista de opções não confirma o formulário com Enter, como os outros campos.
        if (event.key !== "Enter" || !(event.target instanceof HTMLSelectElement)) return;
        event.preventDefault();
        event.target.form?.requestSubmit();
      }}
    >
      <form
        onSubmit={(event) => {
          event.preventDefault();
          onSubmit?.();
        }}
      >
        <h2 id={titleId}>{title}</h2>
        <div className="dialog-body">{children}</div>
        <footer>{footer}</footer>
      </form>
    </dialog>
  );
}

/** Há uma janela esperando resposta? Enquanto houver, os atalhos de arquivo não valem. */
export const hasOpenDialog = (): boolean => document.querySelector("dialog[open]") !== null;
