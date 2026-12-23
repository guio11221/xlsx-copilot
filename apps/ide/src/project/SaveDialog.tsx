import { useState } from "react";
import { Dialog } from "../shell/Dialog.tsx";
import { formatWhen } from "../start/when.ts";

export type SaveAnswer = "save" | "discard" | "cancel";

export interface SaveQuestion {
  /** O documento com alterações. */
  name: string;
  /** O que vai acontecer com ele. */
  reason: { type: "close" } | { type: "new" } | { type: "open"; fileName: string };
  /** Já tem um arquivo de projeto. Sem um, salvar ainda pergunta onde. */
  hasFile: boolean;
  /** Quando foi salvo nesta sessão, em milissegundos. */
  savedAt: number | null;
  /** O .xlsx com exatamente esta versão, se o usuário já a exportou. */
  exportedTo: string | null;
  answer: (answer: SaveAnswer) => void;
}

/** Pergunta o que fazer com as alterações antes de sair ou de trocar de documento. */
export function SaveDialog({ name, reason, hasFile, savedAt, exportedTo, answer }: SaveQuestion) {
  const [now] = useState(Date.now);
  return (
    <Dialog
      title={`Salvar as alterações em “${name}”?`}
      className="save-dialog"
      onClose={() => answer("cancel")}
      onSubmit={() => answer("save")}
      footer={
        <>
          <button type="submit" className="primary" autoFocus>
            {hasFile ? "Salvar" : "Salvar como…"}
          </button>
          <button type="button" onClick={() => answer("discard")}>
            Não salvar
          </button>
          <button type="button" onClick={() => answer("cancel")}>
            Cancelar
          </button>
        </>
      }
    >
      <p>{EXPLANATIONS[reason.type](reason.type === "open" ? reason.fileName : "")}</p>
      <p className="hint">
        {exportedTo
          ? `Esta versão já foi exportada para ${exportedTo}. O projeto guarda também as tabelas e os totais, para continuar editando.`
          : savedAt !== null
            ? `Salvo pela última vez: ${formatWhen(savedAt, now).toLowerCase()}.`
            : hasFile
              ? "O arquivo continua como estava quando foi aberto."
              : "Esta planilha ainda não foi salva em nenhum arquivo."}
      </p>
    </Dialog>
  );
}

const EXPLANATIONS = {
  close: () => "Se sair sem salvar, o que você mudou será perdido.",
  new: () => "Uma planilha nova vai tomar o lugar desta. Sem salvar, o que você mudou será perdido.",
  open: (fileName: string) => `${fileName} vai tomar o lugar desta planilha. Sem salvar, o que você mudou será perdido.`,
};
