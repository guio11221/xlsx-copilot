import { formatAddress, type Position, type TableBlock } from "@xlsx-copilot/core";
import type { Target } from "../grid/target.ts";
import type { Command } from "../document/commands.ts";
import { ColumnFields } from "./ColumnFields.tsx";

interface TableSectionProps {
  table: TableBlock;
  target: Extract<Target, { kind: "header" | "data" }>;
  sheet: number;
  cell: Position;
  errorAt: (field: string) => string | undefined;
  run: (command: Command, mergeKey?: string) => void;
  onSelectCell: (position: Position) => void;
}

/** Propriedades da coluna e ações da linha selecionadas em uma tabela. */
export function TableSection({ table, target, sheet, cell, errorAt, run, onSelectCell }: TableSectionProps) {
  const { block, column } = target;
  const ref = { sheet, block };
  const row = target.kind === "data" && target.row < table.rows.length ? target.row : null;
  /** Mantém a seleção na coluna que o usuário estava editando. */
  const selectColumn = (offset: number) => onSelectCell({ row: cell.row, col: cell.col + offset });

  return (
    <>
      <h2>
        Coluna <span className="address">{formatAddress(cell)}</span>
      </h2>
      <ColumnFields
        key={column}
        table={table}
        index={column}
        headerError={errorAt(`.columns[${column}].header`)}
        formulaError={errorAt(`.columns[${column}].formula`)}
        edit={(command, mergeKey) => run({ ...command, ...ref, column } as Command, mergeKey)}
      />
      <div className="actions" role="group" aria-label="Ações da coluna">
        <button
          type="button"
          onClick={() => {
            run({ type: "insertTableColumn", ...ref, column: column + 1 });
            selectColumn(1);
          }}
        >
          Nova coluna à direita
        </button>
        <button
          type="button"
          disabled={column === 0}
          onClick={() => {
            run({ type: "moveTableColumn", ...ref, column, to: column - 1 });
            selectColumn(-1);
          }}
        >
          Mover para a esquerda
        </button>
        <button
          type="button"
          disabled={column === table.columns.length - 1}
          onClick={() => {
            run({ type: "moveTableColumn", ...ref, column, to: column + 1 });
            selectColumn(1);
          }}
        >
          Mover para a direita
        </button>
        <button
          type="button"
          disabled={table.columns.length === 1}
          onClick={() => {
            run({ type: "deleteTableColumn", ...ref, column });
            if (column === table.columns.length - 1) selectColumn(-1);
          }}
        >
          Excluir coluna
        </button>
      </div>
      <h2>Linhas</h2>
      <div className="actions" role="group" aria-label="Ações das linhas">
        <button type="button" onClick={() => run({ type: "insertTableRows", ...ref, row: table.rows.length, count: 1 })}>
          Nova linha no fim
        </button>
        {row !== null && (
          <>
            <button type="button" onClick={() => run({ type: "insertTableRows", ...ref, row, count: 1 })}>
              Inserir linha acima
            </button>
            <button type="button" onClick={() => run({ type: "deleteTableRows", ...ref, row, count: 1 })}>
              Excluir linha
            </button>
          </>
        )}
      </div>
    </>
  );
}
