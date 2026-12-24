import { type ConditionalFormat, type RuleStyle } from "@xlsx-copilot/core";
import { useState, type CSSProperties } from "react";
import { ruleTouches } from "../document/rules.ts";
import { Icon } from "../icons/Icon.tsx";
import { Field } from "../inspector/fields.tsx";
import type { SheetActions } from "../sheet-actions.ts";
import { Dialog } from "../shell/Dialog.tsx";
import { LimitFields, Options } from "./form.tsx";
import { buildCondition, CONDITION_TYPES, describeCondition, editCondition, newCondition, RULE_STYLES, SCALES, showRange, TEXT_OPERATORS, type ConditionDraft, type ConditionType } from "./drafts.ts";

interface ConditionDialogProps {
  actions: SheetActions;
  /** Abre já criando uma regra deste tipo. `null` mostra as que existem. */
  start: ConditionType | null;
  /** O intervalo selecionado, que uma regra nova usa. */
  range: string;
  onClose: () => void;
}

/** Cria e organiza as regras de formatação condicional. Cada mudança já vale na planilha. */
export function ConditionDialog({ actions, start, range, onClose }: ConditionDialogProps) {
  const [editing, setEditing] = useState<{ index: number | null; draft: ConditionDraft } | null>(() => (start ? { index: null, draft: newCondition(start, range) } : null));
  const [error, setError] = useState<string | null>(null);
  const rules = actions.conditionalFormats;

  const back = () => {
    setError(null);
    if (start) onClose();
    else setEditing(null);
  };
  if (editing) {
    const { index, draft } = editing;
    return (
      <Dialog
        key="form"
        title={index === null ? "Nova regra de formatação" : "Editar regra de formatação"}
        className="rule-dialog"
        onClose={back}
        onSubmit={() => {
          const built = buildCondition(draft, actions.sheetName, actions.sheetNames);
          if (built.rule === undefined) return setError(built.error);
          // Uma regra nova vai na frente, para valer mais que as antigas, como no Excel.
          if (actions.setConditionalFormats(index === null ? [built.rule, ...rules] : rules.with(index, built.rule))) back();
        }}
        footer={
          <>
            <button type="submit" className="primary">{index === null ? "Criar regra" : "Salvar regra"}</button>
            <button type="button" onClick={back}>Cancelar</button>
          </>
        }
      >
        <ConditionForm
          draft={draft}
          onChange={(change) => {
            setError(null);
            setEditing({ index, draft: { ...draft, ...change } });
          }}
        />
        {error && <p className="error" role="alert">{error}</p>}
      </Dialog>
    );
  }

  const move = (index: number, to: number) => actions.setConditionalFormats(rules.toSpliced(index, 1).toSpliced(to, 0, rules[index]!));
  return (
    <Dialog key="list" title="Regras de formatação condicional" className="rule-dialog" onClose={onClose} onSubmit={onClose} footer={<button type="submit" className="primary">Concluir</button>}>
      {rules.length === 0 ? (
        <p className="hint">Esta aba ainda não tem regras. Uma regra muda a aparência das células conforme o valor delas.</p>
      ) : (
        <>
          <p className="hint">Quando duas regras mudam a mesma coisa, vale a de cima.</p>
          <ol className="rule-list">
            {rules.map((rule, index) => (
              <li key={index} className={ruleTouches(rule, actions.area) ? "current" : undefined}>
                <RuleSample rule={rule} />
                <button type="button" className="plain rule-name" title="Editar a regra" onClick={() => setEditing({ index, draft: editCondition(rule) })}>
                  <span>{describeCondition(rule)}</span>
                  <small>{showRange(rule.range)}</small>
                </button>
                <button type="button" className="icon-button" aria-label={`Subir a regra ${index + 1}`} title="Subir" disabled={index === 0} onClick={() => move(index, index - 1)}>
                  <Icon name="moveUp" />
                </button>
                <button type="button" className="icon-button" aria-label={`Descer a regra ${index + 1}`} title="Descer" disabled={index === rules.length - 1} onClick={() => move(index, index + 1)}>
                  <Icon name="moveDown" />
                </button>
                <button type="button" className="icon-button" aria-label={`Apagar a regra ${index + 1}`} title="Apagar" onClick={() => actions.setConditionalFormats(rules.toSpliced(index, 1))}>
                  <Icon name="close" />
                </button>
              </li>
            ))}
          </ol>
        </>
      )}
      <button type="button" className="link plain" data-focus={rules.length === 0 || undefined} onClick={() => setEditing({ index: null, draft: newCondition("compare", range) })}>
        Nova regra
      </button>
    </Dialog>
  );
}

const toCss = ({ fill, color, bold, italic, underline, strike }: RuleStyle): CSSProperties => ({
  ...(fill && { backgroundColor: fill }),
  ...(color && { color }),
  fontWeight: bold ? 700 : 400,
  fontStyle: italic ? "italic" : "normal",
  textDecoration: [underline && "underline", strike && "line-through"].filter(Boolean).join(" ") || "none",
});

const gradient = (colors: readonly string[]): CSSProperties => ({ backgroundImage: `linear-gradient(to right, ${colors.join(", ")})` });

function RuleSample({ rule }: { rule: ConditionalFormat }) {
  if (rule.type === "scale") return <span className="rule-sample" style={gradient(rule.colors)} />;
  if (rule.type === "bar") return <span className="rule-sample" style={{ backgroundImage: `linear-gradient(to right, ${rule.color} 60%, transparent 60%)` }} />;
  return <span className="rule-sample" style={toCss(rule.style)}>Abc</span>;
}

function ConditionForm({ draft, onChange }: { draft: ConditionDraft; onChange: (change: Partial<ConditionDraft>) => void }) {
  const { type, style } = draft;
  const hasStyle = type !== "scale" && type !== "bar";
  const invert = (normal: string, inverted: string) => (
    <Options label="Aplicar em" value={String(draft.inverted)} options={{ false: normal, true: inverted }} onChange={(value) => onChange({ inverted: value === "true" })} />
  );
  const restyle = (change: Partial<Record<keyof RuleStyle, string | boolean | undefined>>) =>
    onChange({ style: Object.fromEntries(Object.entries({ ...style, ...change }).filter(([, value]) => value !== undefined && value !== false)) as RuleStyle });

  return (
    <>
      <div className="form-row">
        <Options label="Tipo de regra" value={type} options={CONDITION_TYPES} onChange={(value) => onChange({ type: value, inverted: false })} />
        <Field label="Vale para">{(props) => <input {...props} type="text" className="code" spellCheck={false} value={draft.range} onChange={(event) => onChange({ range: event.target.value })} />}</Field>
      </div>
      {type === "compare" && <LimitFields draft={draft} onChange={onChange} />}
      {type === "text" && (
        <div className="form-row">
          <Options label="O texto" value={draft.textOperator} options={TEXT_OPERATORS} onChange={(textOperator) => onChange({ textOperator })} />
          <Field label="Texto procurado">{(props) => <input {...props} type="text" data-focus maxLength={255} value={draft.text} onChange={(event) => onChange({ text: event.target.value })} />}</Field>
        </div>
      )}
      {type === "top" && (
        <div className="form-row three">
          {invert("Os maiores", "Os menores")}
          <Field label="Quantidade">{(props) => <input {...props} type="text" inputMode="numeric" value={draft.count} onChange={(event) => onChange({ count: event.target.value })} />}</Field>
          <Options label="Contados em" value={String(draft.percent)} options={{ false: "itens", true: "% da lista" }} onChange={(value) => onChange({ percent: value === "true" })} />
        </div>
      )}
      {type === "average" && invert("Valores acima da média", "Valores abaixo da média")}
      {type === "duplicate" && invert("Valores que se repetem", "Valores que aparecem uma vez só")}
      {type === "blank" && invert("Células vazias", "Células preenchidas")}
      {type === "formula" && (
        <Field label="Fórmula" hint="Escreva para a primeira célula do intervalo, como =$D2>100. Nas outras, os endereços sem $ se deslocam.">
          {(props) => <input {...props} type="text" className="code" data-focus spellCheck={false} value={draft.formula} onChange={(event) => onChange({ formula: event.target.value })} />}
        </Field>
      )}
      {type === "scale" && (
        <fieldset className="choices">
          <legend>Do menor ao maior valor</legend>
          {Object.entries(SCALES).map(([name, colors]) => (
            <button key={name} type="button" className="choice" aria-label={name} title={name} aria-pressed={colors.join() === draft.colors.join()} style={gradient(colors)} onClick={() => onChange({ colors })} />
          ))}
        </fieldset>
      )}
      {type === "bar" && <ColorField label="Cor da barra" value={draft.bar} fallback="#638EC6" onChange={(bar) => onChange({ bar: bar ?? "#638EC6" })} />}
      {hasStyle && (
        <>
          <fieldset className="choices">
            <legend>Aparência</legend>
            {Object.entries(RULE_STYLES).map(([name, look]) => (
              <button key={name} type="button" className="choice" title={name} aria-pressed={JSON.stringify(look) === JSON.stringify(style)} style={toCss(look)} onClick={() => onChange({ style: look })}>
                {name}
              </button>
            ))}
          </fieldset>
          <div className="look-row">
            <ColorField label="Fundo" value={style.fill} fallback="#FFFFFF" canClear onChange={(fill) => restyle({ fill })} />
            <ColorField label="Texto" value={style.color} fallback="#000000" canClear onChange={(color) => restyle({ color })} />
            {(["bold", "italic", "underline", "strike"] as const).map((name) => (
              <label key={name}>
                <input type="checkbox" checked={style[name] === true} onChange={(event) => restyle({ [name]: event.target.checked })} />
                {{ bold: "Negrito", italic: "Itálico", underline: "Sublinhado", strike: "Tachado" }[name]}
              </label>
            ))}
          </div>
          <label className="check">
            <input type="checkbox" checked={draft.stop} onChange={(event) => onChange({ stop: event.target.checked })} />
            Quando valer, ignorar as regras de baixo
          </label>
        </>
      )}
    </>
  );
}

interface ColorFieldProps {
  label: string;
  value: string | undefined;
  /** A cor que o seletor mostra quando nenhuma foi escolhida. */
  fallback: string;
  canClear?: boolean;
  onChange: (color: string | undefined) => void;
}

function ColorField({ label, value, fallback, canClear, onChange }: ColorFieldProps) {
  return (
    <span className="color-field">
      <label>
        {label}
        <input type="color" value={(value ?? fallback).toLowerCase()} onChange={(event) => onChange(event.target.value.toUpperCase())} />
      </label>
      {canClear && value && (
        <button type="button" className="icon-button" aria-label={`Tirar a cor: ${label.toLowerCase()}`} title="Tirar a cor" onClick={() => onChange(undefined)}>
          <Icon name="close" />
        </button>
      )}
    </span>
  );
}
