import { formatToPortuguese, fromPortuguese, isColumnKey, readPortugueseFormat, toPortuguese, type ColumnType, type NumericFormat, type TableBlock } from "@xlsx-copilot/core";
import { useRef, useState } from "react";
import type { Command } from "../document/commands.ts";
import { DraftField, Field, TextField, useMergeKey } from "./fields.tsx";

const TYPES: Record<ColumnType, string> = {
  text: "Texto",
  number: "Número",
  currency: "Moeda",
  percent: "Porcentagem",
  date: "Data",
  custom: "Personalizado",
  boolean: "Verdadeiro ou falso",
  formula: "Fórmula",
};

const FORMATS: Record<NumericFormat["type"], string> = {
  number: TYPES.number,
  currency: TYPES.currency,
  percent: TYPES.percent,
  date: TYPES.date,
  custom: TYPES.custom,
};

const CURRENCIES = { BRL: "Real (R$)", USD: "Dólar ($)", EUR: "Euro (€)" } as const;

/** Um comando de coluna sem a localização, que o painel completa. */
type ColumnCommand = Command extends infer C
  ? C extends { type: "setHeader" | "renameKey" | "setColumnType" | "setFormat" | "setFormula" }
    ? Omit<C, "sheet" | "block" | "column">
    : never
  : never;

interface ColumnFieldsProps {
  table: TableBlock;
  index: number;
  headerError: string | undefined;
  formulaError: string | undefined;
  edit: (command: ColumnCommand, mergeKey?: string) => void;
}

/** Propriedades de uma coluna. Quais aparecem depende do tipo. */
export function ColumnFields({ table, index, headerError, formulaError, edit }: ColumnFieldsProps) {
  const column = table.columns[index]!;
  const others = table.columns.filter((_, position) => position !== index);
  const format = column.type === "formula" ? column.format : isNumeric(column) ? column : undefined;

  return (
    <>
      <TextField
        label="Título"
        value={column.header}
        error={headerError}
        onChange={(header, mergeKey) => edit({ type: "setHeader", header }, mergeKey)}
      />
      <DraftField
        label="Nome nas fórmulas"
        value={column.key}
        validate={(key) =>
          !isColumnKey(key)
            ? "Use letras sem acento, números e _, começando por letra."
            : others.some((other) => other.key === key)
              ? "Outra coluna já usa este nome."
              : undefined
        }
        onCommit={(key) => edit({ type: "renameKey", key })}
      />
      <Field label="Tipo">
        {(props) => (
          <select {...props} value={column.type} onChange={(event) => edit({ type: "setColumnType", columnType: event.target.value as ColumnType })}>
            {Object.entries(TYPES).map(([type, name]) => (
              <option key={type} value={type}>{name}</option>
            ))}
          </select>
        )}
      </Field>
      {column.type === "formula" && (
        <>
          <FormulaField
            value={column.formula}
            error={formulaError}
            columns={others}
            onChange={(formula, mergeKey) => edit({ type: "setFormula", formula }, mergeKey)}
          />
          <Field label="Mostrar resultado como">
            {(props) => (
              <select
                {...props}
                value={column.format?.type ?? ""}
                onChange={(event) => edit({ type: "setFormat", format: createFormat(event.target.value) })}
              >
                <option value="">Automático</option>
                {Object.entries(FORMATS).map(([type, name]) => (
                  <option key={type} value={type}>{name}</option>
                ))}
              </select>
            )}
          </Field>
        </>
      )}
      {format && <FormatFields format={format} onChange={(next) => edit({ type: "setFormat", format: next })} />}
    </>
  );
}

function isNumeric<T extends { type: string }>(column: T): column is T & NumericFormat {
  return column.type in FORMATS;
}

function createFormat(type: string): NumericFormat | null {
  if (type === "currency") return { type, currency: "BRL" };
  if (type === "custom") return { type, code: "General" };
  if (type === "number" || type === "percent" || type === "date") return { type };
  return null;
}

function FormatFields({ format, onChange }: { format: NumericFormat; onChange: (format: NumericFormat) => void }) {
  if (format.type === "date") return null;
  if (format.type === "custom") {
    const errorOf = (text: string) => {
      const read = readPortugueseFormat(text);
      return "error" in read ? read.error : undefined;
    };
    const commit = (text: string) => {
      const read = readPortugueseFormat(text);
      if ("code" in read) onChange({ type: "custom", code: read.code });
    };
    return <DraftField label="Código do formato" value={formatToPortuguese(format.code)} validate={errorOf} onCommit={commit} />;
  }
  // Remonta só com os campos do formato: `format` pode ser a coluna inteira.
  const build = (decimals: number | undefined, currency = format.type === "currency" ? format.currency : "BRL"): NumericFormat => {
    const places = decimals === undefined ? {} : { decimals };
    return format.type === "currency" ? { type: "currency", currency, ...places } : { type: format.type, ...places };
  };

  return (
    <>
      {format.type === "currency" && (
        <Field label="Moeda">
          {(props) => (
            <select
              {...props}
              value={format.currency}
              onChange={(event) => onChange(build(format.decimals, event.target.value as keyof typeof CURRENCIES))}
            >
              {Object.entries(CURRENCIES).map(([code, name]) => (
                <option key={code} value={code}>{name}</option>
              ))}
            </select>
          )}
        </Field>
      )}
      <Field label="Casas decimais">
        {(props) => (
          <select
            {...props}
            value={format.decimals ?? ""}
            onChange={(event) => onChange(build(event.target.value === "" ? undefined : Number(event.target.value)))}
          >
            <option value="">{format.type === "number" ? "Automático" : "Padrão (2)"}</option>
            {Array.from({ length: 11 }, (_, places) => (
              <option key={places} value={places}>{places}</option>
            ))}
          </select>
        )}
      </Field>
    </>
  );
}

interface FormulaFieldProps {
  value: string;
  error: string | undefined;
  columns: TableBlock["columns"];
  onChange: (formula: string, mergeKey: string) => void;
}

/** Campo da fórmula, com botões que inserem as outras colunas no ponto do cursor. */
function FormulaField({ value, error, columns, onChange }: FormulaFieldProps) {
  const input = useRef<HTMLTextAreaElement>(null);
  const merge = useMergeKey();
  // Traduzir de volta a cada letra mudaria o texto sob o cursor.
  const [draft, setDraft] = useState<string | null>(null);
  const write = (text: string) => {
    setDraft(text);
    onChange(fromPortuguese(text.replace(/^\s*=/, "")), merge.current());
  };

  const insert = (key: string) => {
    const element = input.current!;
    element.focus();
    // Usa a edição do próprio navegador para o cursor ficar depois do texto inserido.
    element.setRangeText(`{${key}}`, element.selectionStart, element.selectionEnd, "end");
    write(element.value);
  };

  return (
    <>
      <Field label="Fórmula" error={error} hint="Vale para a coluna toda. Clique em um nome abaixo para inserir.">
        {(props) => (
          <textarea
            {...props}
            ref={input}
            className="code"
            rows={3}
            value={draft ?? toPortuguese(value)}
            onFocus={(event) => {
              merge.begin();
              setDraft(event.target.value);
            }}
            onBlur={() => setDraft(null)}
            onChange={(event) => write(event.target.value)}
            spellCheck={false}
          />
        )}
      </Field>
      <div className="chips" role="group" aria-label="Inserir coluna na fórmula">
        {columns.map(({ key }) => (
          <button key={key} type="button" className="code" onClick={() => insert(key)}>
            {`{${key}}`}
          </button>
        ))}
      </div>
    </>
  );
}
