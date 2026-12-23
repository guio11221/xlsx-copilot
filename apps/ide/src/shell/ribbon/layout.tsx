import type { ReactNode } from "react";

/** Um grupo da faixa, com o nome embaixo. */
export function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="ribbon-group" role="group" aria-label={label}>
      <div className="ribbon-tools">{children}</div>
      <span aria-hidden="true">{label}</span>
    </div>
  );
}

/** Botões pequenos, um embaixo do outro. */
export const Rows = ({ children }: { children: ReactNode }) => <div className="tool-rows">{children}</div>;
export const Row = ({ children }: { children: ReactNode }) => <div className="tool-row">{children}</div>;
/** Muitos botões do mesmo tipo, em duas linhas. */
export const Columns = ({ children }: { children: ReactNode }) => <div className="tool-columns">{children}</div>;
