import { formatAddress, type Position, type PreviewSheet, type WorkbookSpec } from "@xlsx-copilot/core";
import type { Target } from "../grid/target.ts";
import type { Command } from "../document/commands.ts";
import type { LocatedProblem } from "../problems/ProblemPanel.tsx";
import { Dismiss16Regular } from "@fluentui/react-icons";
import { PositionFields } from "./PositionFields.tsx";
import { SummaryFields } from "./SummaryFields.tsx";
import { TableSection } from "./TableSection.tsx";
import { TextBlockFields } from "./TextBlockFields.tsx";

interface InspectorProps {
  spec: WorkbookSpec;
  sheetIndex: number;
  sheet: PreviewSheet;
  target: Target | null;
  cell: Position;
  problems: readonly LocatedProblem[];
  run: (command: Command, mergeKey?: string) => void;
  /** Como `run`, mas mantém o bloco selecionado se o comando o mover. */
  runAndFollow: (command: Command, block: number, mergeKey?: string) => void;
  onSelectCell: (position: Position) => void;
  onClose: () => void;
}

/** Painel de propriedades da tabela, do texto ou do total selecionado. */
export function Inspector(props: InspectorProps) {
  const { spec, sheetIndex, sheet, target, cell, problems, run, runAndFollow, onSelectCell, onClose } = props;
  const { blocks } = spec.sheets[sheetIndex]!;
  const block = target ? blocks[target.block] : undefined;
  const errorAt = (path: string) => problems.find((problem) => problem.path === path)?.message;

  return (
    <aside className="inspector" aria-label="Propriedades">
      <header>
        <h2>Propriedades</h2>
        <button type="button" className="icon-button" aria-label="Fechar painel" onClick={onClose}>
          <Dismiss16Regular />
        </button>
      </header>
      {!target || !block ? (
        <p className="hint">Selecione uma célula de uma tabela para ver as propriedades da coluna.</p>
      ) : (
        // Ao trocar de bloco, os campos começam do zero, sem restos do anterior.
        <div key={block.id}>
          {block.type === "text" && (
            <TextBlockFields
              block={block}
              error={errorAt(`sheets[${sheetIndex}].blocks[${target.block}].text`)}
              edit={(command, mergeKey) => run({ ...command, sheet: sheetIndex, block: target.block }, mergeKey)}
            />
          )}
          {block.type === "summary" && (
            <SummaryFields
              block={block}
              blocks={blocks}
              errorAt={(field) => errorAt(`sheets[${sheetIndex}].blocks[${target.block}]${field}`)}
              onChange={(change, mergeKey) =>
                runAndFollow({ type: "setSummary", sheet: sheetIndex, block: target.block, change }, target.block, mergeKey)
              }
            />
          )}
          {block.type === "table" && (target.kind === "header" || target.kind === "data") && (
            <TableSection
              table={block}
              target={target}
              sheet={sheetIndex}
              cell={cell}
              errorAt={(field) => errorAt(`sheets[${sheetIndex}].blocks[${target.block}]${field}`)}
              run={run}
              onSelectCell={onSelectCell}
            />
          )}
          <PositionFields
            block={block}
            blocks={blocks}
            currentAddress={currentAddress(sheet, target.block)}
            errorAt={(field) => errorAt(`sheets[${sheetIndex}].blocks[${target.block}]${field}`)}
            onChange={(position, mergeKey) =>
              runAndFollow({ type: "setPosition", sheet: sheetIndex, block: target.block, position }, target.block, mergeKey)
            }
          />
          <div className="actions">
            <button
              type="button"
              onClick={() => {
                run({ type: "removeBlock", sheet: sheetIndex, block: target.block });
                // Volta a valer a célula: o índice agora é de outro bloco.
                onSelectCell(cell);
              }}
            >
              {block.type === "table" ? "Excluir tabela" : block.type === "text" ? "Excluir texto" : "Excluir resumo"}
            </button>
          </div>
        </div>
      )}
    </aside>
  );
}

function currentAddress(sheet: PreviewSheet, block: number): string {
  const area = sheet.blocks.find(({ index }) => index === block)?.areas[0];
  return area ? formatAddress({ row: area.top, col: area.left }) : "A1";
}
