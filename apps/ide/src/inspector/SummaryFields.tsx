import type { Block, SummaryBlock } from "@xlsx-copilot/core";
import { blockName, FUNCTION_NAMES, suggestedLabel, tableIdOf, type SummaryFunction } from "../document/blocks.ts";
import type { SummaryChange } from "../document/commands.ts";
import { Field, TextField } from "./fields.tsx";

interface SummaryFieldsProps {
  block: SummaryBlock;
  blocks: readonly Block[];
  /** Erro de um campo do bloco, como `.fn`. Vazio é o bloco inteiro. */
  errorAt: (field: string) => string | undefined;
  onChange: (change: SummaryChange, mergeKey?: string) => void;
}

/** Propriedades de um resumo: o que calcular, de qual coluna e com que rótulo. */
export function SummaryFields({ block, blocks, errorAt, onChange }: SummaryFieldsProps) {
  const tables = blocks.filter((candidate) => candidate.type === "table");
  const table = tables.find(({ id }) => id === tableIdOf(block));

  const changeFunction = (fn: SummaryFunction) =>
    // O rótulo acompanha o cálculo enquanto for o sugerido.
    onChange(block.label === suggestedLabel(block.fn) ? { fn, label: suggestedLabel(fn) } : { fn });

  return (
    <>
      <h2>Resumo</h2>
      <Field label="Cálculo" error={errorAt(".fn")}>
        {(props) => (
          <select {...props} value={block.fn} onChange={(event) => changeFunction(event.target.value as SummaryFunction)}>
            {Object.entries(FUNCTION_NAMES).map(([fn, name]) => (
              <option key={fn} value={fn}>{name}</option>
            ))}
          </select>
        )}
      </Field>
      {(tables.length > 1 || !table) && (
        <Field label="Tabela" error={table ? undefined : "Escolha a tabela a resumir."}>
          {(props) => (
            <select
              {...props}
              value={table?.id ?? ""}
              onChange={(event) => {
                const next = tables.find(({ id }) => id === event.target.value);
                if (next) onChange({ table: next.id, column: next.columns[0]!.key });
              }}
            >
              {!table && <option value="" />}
              {tables.map((candidate) => (
                <option key={candidate.id} value={candidate.id}>{blockName(candidate, blocks)}</option>
              ))}
            </select>
          )}
        </Field>
      )}
      <Field label="Coluna" error={errorAt(".column")}>
        {(props) => (
          <select {...props} value={block.column} onChange={(event) => onChange({ column: event.target.value })}>
            {table?.columns.every(({ key }) => key !== block.column) && <option value={block.column}>{block.column}</option>}
            {table?.columns.map(({ key, header }) => (
              <option key={key} value={key}>{header || key}</option>
            ))}
          </select>
        )}
      </Field>
      <TextField
        label="Rótulo"
        value={block.label ?? ""}
        error={errorAt(".label")}
        onChange={(label, mergeKey) => onChange({ label }, mergeKey)}
      />
    </>
  );
}
