import { parseNumber } from "@xlsx-copilot/core";
import { useState } from "react";
import type { GoalResult } from "../document/goal-seek.ts";
import { Field } from "../inspector/fields.tsx";
import type { SheetActions } from "../sheet-actions.ts";
import { Dialog } from "../shell/Dialog.tsx";

interface GoalDialogProps {
  actions: SheetActions;
  /** A célula selecionada, se tiver uma fórmula. */
  formula: string;
  onClose: () => void;
}

const show = (value: number) => value.toLocaleString("pt-BR", { maximumFractionDigits: 6 });

/** Acha o valor de uma célula que faz uma fórmula chegar a um resultado. */
export function GoalDialog({ actions, formula, onClose }: GoalDialogProps) {
  const [draft, setDraft] = useState({ formula, goal: "", input: "" });
  const [error, setError] = useState<string | null>(null);
  const [found, setFound] = useState<GoalResult | null>(null);
  const change = (next: Partial<typeof draft>) => {
    setError(null);
    setFound(null);
    setDraft({ ...draft, ...next });
  };
  const seek = () => {
    const percent = /^(.*\d)\s*%$/.exec(draft.goal.trim());
    const number = parseNumber(percent ? percent[1]! : draft.goal.trim());
    if (number === null) return setError("Digite o resultado desejado como um número.");
    const result = actions.seekGoal(draft.formula, percent ? number / 100 : number, draft.input);
    if (typeof result === "string") setError(result);
    else setFound(result);
  };

  return (
    <Dialog
      title="Atingir meta"
      className="goal-dialog"
      onClose={onClose}
      onSubmit={() => {
        if (!found) return seek();
        if (actions.applyGoal(draft.input, found)) onClose();
      }}
      footer={
        <>
          <button type="submit" className="primary">{found ? "Usar este valor" : "Calcular"}</button>
          <button type="button" onClick={onClose}>Cancelar</button>
        </>
      }
    >
      <Field label="Célula com a fórmula">{(props) => <input {...props} type="text" className="code" data-focus={formula === "" || undefined} spellCheck={false} value={draft.formula} onChange={(event) => change({ formula: event.target.value })} />}</Field>
      <Field label="Resultado desejado">{(props) => <input {...props} type="text" inputMode="decimal" data-focus={formula !== "" || undefined} value={draft.goal} onChange={(event) => change({ goal: event.target.value })} />}</Field>
      <Field label="Mudando o valor da célula" hint="Uma célula com um número, que a fórmula usa.">{(props) => <input {...props} type="text" className="code" spellCheck={false} value={draft.input} onChange={(event) => change({ input: event.target.value })} />}</Field>
      <div role="status">
        {found && (
          <p className={found.isExact ? "goal-found" : "error"}>
            {found.isExact
              ? `Com ${show(found.input)} em ${draft.input.toUpperCase()}, o resultado é ${show(found.output)}.`
              : `Não foi possível chegar à meta. O mais perto é ${show(found.output)}, com ${show(found.input)} em ${draft.input.toUpperCase()}.`}
          </p>
        )}
      </div>
      {error && <p className="error" role="alert">{error}</p>}
    </Dialog>
  );
}
