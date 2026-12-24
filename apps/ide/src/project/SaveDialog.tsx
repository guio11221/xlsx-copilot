import { useState } from "react";
import { Icon } from "../icons/Icon.tsx";
import { Dialog } from "../shell/Dialog.tsx";
import { formatWhen } from "../start/when.ts";

export type SaveAnswer = "save" | "discard" | "cancel";

export interface SaveQuestion {
  /** O documento com alterações. */
  name: string;
  /** O que vai acontecer com ele. */
  reason: { type: "close" } | { type: "new" } | { type: "open"; fileName: string };
  /** Já tem um arquivo .xlsx. Sem um, salvar ainda pergunta onde. */
  hasFile: boolean;
  /** Quando foi salvo nesta sessão, em milissegundos. */
  savedAt: number | null;
  /** A cópia com exatamente esta versão, se o usuário já a exportou. */
  exportedTo: string | null;
  answer: (answer: SaveAnswer) => void;
}

/** Os botões dizem também o que vem depois, para ninguém precisar reler a pergunta. */
const LABELS = {
  close: { save: "Salvar e sair", discard: "Sair sem salvar" },
  new: { save: "Salvar e criar", discard: "Criar sem salvar" },
  open: { save: "Salvar e abrir", discard: "Abrir sem salvar" },
};

/** Pergunta o que fazer com as alterações antes de sair ou de trocar de documento. */
export function SaveDialog({ name, reason, hasFile, savedAt, exportedTo, answer }: SaveQuestion) {
  const [now] = useState(Date.now);
  const labels = LABELS[reason.type];
  return (
    <Dialog
      title={`Salvar as alterações em “${name}”?`}
      className="save-dialog"
      onClose={() => answer("cancel")}
      onSubmit={() => answer("save")}
      footer={
        <>
          <button type="submit" className="primary" autoFocus>
            {labels.save}
          </button>
          <button type="button" onClick={() => answer("discard")}>
            {labels.discard}
          </button>
          <button type="button" onClick={() => answer("cancel")}>
            Cancelar
          </button>
        </>
      }
    >
      {reason.type !== "close" && (
        <div className="swap">
          <div>
            <strong title={name}>{name}</strong>
            <small>Com alterações não salvas</small>
          </div>
          <Icon name="back" />
          <div>
            <strong title={reason.type === "open" ? reason.fileName : undefined}>{reason.type === "open" ? reason.fileName : "Nova planilha"}</strong>
            <small>Vai ocupar o lugar dela</small>
          </div>
        </div>
      )}
      <p>Sem salvar, o que você mudou será perdido.</p>
      <p className="hint">
        {exportedTo
          ? `Esta versão já foi exportada para ${exportedTo}, sem as tabelas e os totais editáveis.`
          : savedAt !== null
            ? `Salvo pela última vez: ${formatWhen(savedAt, now).toLowerCase()}.`
            : hasFile
              ? "O arquivo continua como estava quando foi aberto."
              : "Esta planilha ainda não tem um arquivo. Ao salvar, você escolhe onde."}
      </p>
    </Dialog>
  );
}
