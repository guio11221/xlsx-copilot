import type { Comparison } from "@xlsx-copilot/core";
import { Field } from "../inspector/fields.tsx";
import { COMPARISONS, usesTwo } from "./drafts.ts";

interface OptionsProps<Value extends string> {
  label: string;
  value: Value;
  options: Record<Value, string>;
  onChange: (value: Value) => void;
}

/** Uma escolha entre poucas opções, com o nome de cada uma. */
export function Options<Value extends string>({ label, value, options, onChange }: OptionsProps<Value>) {
  return (
    <Field label={label}>
      {(props) => (
        <select {...props} value={value} onChange={(event) => onChange(event.target.value as Value)}>
          {Object.entries<string>(options).map(([id, name]) => <option key={id} value={id}>{name}</option>)}
        </select>
      )}
    </Field>
  );
}

interface Limits {
  operator: Comparison;
  value: string;
  other: string;
}

/** A comparação com um valor ou com dois. */
export function LimitFields({ draft, hint, onChange }: { draft: Limits; hint?: string; onChange: (change: Partial<Limits>) => void }) {
  const isPair = usesTwo(draft.operator);
  return (
    <>
      <div className={isPair ? "form-row three" : "form-row"}>
        <Options label="Condição" value={draft.operator} options={COMPARISONS} onChange={(operator) => onChange({ operator })} />
        <Field label={isPair ? "De" : "Valor"}>{(props) => <input {...props} type="text" data-focus spellCheck={false} value={draft.value} onChange={(event) => onChange({ value: event.target.value })} />}</Field>
        {isPair && <Field label="Até">{(props) => <input {...props} type="text" spellCheck={false} value={draft.other} onChange={(event) => onChange({ other: event.target.value })} />}</Field>}
      </div>
      <p className="hint">{hint ?? "Um número, um texto, uma data ou uma fórmula, como =$D$1."}</p>
    </>
  );
}
