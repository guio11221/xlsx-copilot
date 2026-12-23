import { useState } from "react";
import { Field } from "../inspector/fields.tsx";
import { Dialog } from "./Dialog.tsx";

interface SizeDialogProps {
  title: string;
  label: string;
  /** O tamanho atual, para começar por ele. */
  value: number;
  max: number;
  onApply: (value: number) => void;
  onClose: () => void;
}

/** Pede uma medida exata, para o que arrastar a borda não acerta. */
export function SizeDialog({ title, label, value, max, onApply, onClose }: SizeDialogProps) {
  const [text, setText] = useState(String(value).replace(".", ","));
  const number = /^\d+([.,]\d+)?$/.test(text.trim()) ? Number(text.trim().replace(",", ".")) : NaN;
  const isValid = number >= 1 && number <= max;
  return (
    <Dialog
      title={title}
      className="size-dialog"
      onClose={onClose}
      onSubmit={() => {
        if (!isValid) return;
        onClose();
        onApply(number);
      }}
      footer={
        <>
          <button type="submit" className="primary" disabled={!isValid}>Aplicar</button>
          <button type="button" onClick={onClose}>Cancelar</button>
        </>
      }
    >
      <Field label={label} error={isValid ? undefined : `Digite um número de 1 a ${max}.`}>
        {(props) => <input {...props} type="text" inputMode="decimal" autoFocus value={text} onFocus={(event) => event.target.select()} onChange={(event) => setText(event.target.value)} />}
      </Field>
    </Dialog>
  );
}
