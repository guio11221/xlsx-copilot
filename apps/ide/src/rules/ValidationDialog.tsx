import { useState } from "react";
import { Field } from "../inspector/fields.tsx";
import type { SheetActions } from "../sheet-actions.ts";
import { Dialog } from "../shell/Dialog.tsx";
import { buildValidation, editValidation, newValidation, VALIDATION_TYPES, type ValidationDraft } from "./drafts.ts";
import { LimitFields, Options } from "./form.tsx";

interface ValidationDialogProps {
  actions: SheetActions;
  range: string;
  onClose: () => void;
}

const LEVELS = { stop: "Recusar o valor", warning: "Avisar e aceitar", information: "Informar e aceitar" };
const HINTS = { integer: "Números, ou uma fórmula, como =$D$1.", number: "Números, ou uma fórmula, como =$D$1.", date: "Datas, como 31/12/2026, ou uma fórmula, como =HOJE().", time: "Horas, como 18:30, ou uma fórmula.", length: "A quantidade de caracteres." };

/** Define o que pode ser digitado nas células selecionadas. */
export function ValidationDialog({ actions, range, onClose }: ValidationDialogProps) {
  const [current] = useState(() => actions.activeValidation);
  const [draft, setDraft] = useState<ValidationDraft>(() => (current ? editValidation(current) : newValidation(range)));
  const [error, setError] = useState<string | null>(null);
  const change = (next: Partial<ValidationDraft>) => {
    setError(null);
    setDraft({ ...draft, ...next });
  };
  const { type } = draft;

  return (
    <Dialog
      title="Validação de dados"
      className="rule-dialog"
      onClose={onClose}
      onSubmit={() => {
        const built = buildValidation(draft, actions.sheetName, actions.sheetNames);
        if (built.rule === undefined) return setError(built.error);
        if (actions.setValidation(built.rule, current)) onClose();
      }}
      footer={
        <>
          {current && <button type="button" className="aside" onClick={() => actions.removeValidation(current) && onClose()}>Tirar a validação</button>}
          <button type="submit" className="primary">Aplicar</button>
          <button type="button" onClick={onClose}>Cancelar</button>
        </>
      }
    >
      <div className="form-row">
        <Options label="Aceitar" value={type} options={VALIDATION_TYPES} onChange={(next) => change({ type: next })} />
        <Field label="Vale para">{(props) => <input {...props} type="text" className="code" spellCheck={false} value={draft.range} onChange={(event) => change({ range: event.target.value })} />}</Field>
      </div>
      {type === "list" ? (
        <Field label="Opções" hint="Uma por linha, ou o intervalo em que elas estão, como =Listas!A2:A20.">
          {(props) => <textarea {...props} rows={4} data-focus spellCheck={false} value={draft.options} onKeyDown={(event) => event.key === "Enter" && !event.ctrlKey && event.stopPropagation()} onChange={(event) => change({ options: event.target.value })} />}
        </Field>
      ) : type === "formula" ? (
        <Field label="Fórmula" hint="O valor é aceito quando ela dá VERDADEIRO. Escreva para a primeira célula, como =CONT.SE(A$2:A$99;A2)=1.">
          {(props) => <input {...props} type="text" className="code" data-focus spellCheck={false} value={draft.formula} onChange={(event) => change({ formula: event.target.value })} />}
        </Field>
      ) : (
        <LimitFields key={type} draft={draft} hint={HINTS[type]} onChange={change} />
      )}
      <label className="check">
        <input type="checkbox" checked={draft.required} onChange={(event) => change({ required: event.target.checked })} />
        Não aceitar a célula vazia
      </label>
      <h3>Aviso ao selecionar a célula</h3>
      <div className="form-row title-row">
        <Field label="Título">{(props) => <input {...props} type="text" maxLength={32} value={draft.promptTitle} onChange={(event) => change({ promptTitle: event.target.value })} />}</Field>
        <Field label="Texto">{(props) => <input {...props} type="text" maxLength={255} value={draft.prompt} onChange={(event) => change({ prompt: event.target.value })} />}</Field>
      </div>
      <h3>Ao digitar um valor inválido</h3>
      <div className="form-row">
        <Options label="O que fazer" value={draft.level} options={LEVELS} onChange={(level) => change({ level })} />
        <Field label="Título">{(props) => <input {...props} type="text" maxLength={32} value={draft.errorTitle} onChange={(event) => change({ errorTitle: event.target.value })} />}</Field>
      </div>
      <Field label="Mensagem">{(props) => <input {...props} type="text" maxLength={225} value={draft.error} onChange={(event) => change({ error: event.target.value })} />}</Field>
      {error && <p className="error" role="alert">{error}</p>}
    </Dialog>
  );
}
