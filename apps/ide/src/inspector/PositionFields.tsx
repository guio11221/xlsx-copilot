import { parseAddress, type Block } from "@xlsx-copilot/core";
import { blockName, dependsOn, type BlockPosition } from "../document/blocks.ts";
import { DraftField, Field, useMergeKey } from "./fields.tsx";

interface PositionFieldsProps {
  block: Block;
  blocks: readonly Block[];
  /** Célula em que o bloco está agora, usada ao trocar para posição fixa. */
  currentAddress: string;
  errorAt: (field: string) => string | undefined;
  onChange: (position: BlockPosition, mergeKey?: string) => void;
}

/** Posição de um bloco: em uma célula fixa ou acompanhando outro bloco. */
export function PositionFields({ block, blocks, currentAddress, errorAt, onChange }: PositionFieldsProps) {
  const merge = useMergeKey();
  // Oferecer um bloco que depende deste criaria uma referência circular.
  const candidates = blocks.filter((other) => other !== block && !dependsOn(blocks, other.id, block.id));

  return (
    <>
      <h2>Posição</h2>
      <Field label="Onde fica" error={errorAt("") ?? errorAt(".below")}>
        {(props) => (
          <select
            {...props}
            value={block.below ?? ""}
            onChange={(event) =>
              onChange(event.target.value === "" ? { at: currentAddress } : { below: event.target.value, gap: block.gap ?? 1 })
            }
          >
            <option value="">Em uma célula fixa</option>
            {block.below !== undefined && candidates.every(({ id }) => id !== block.below) && (
              <option value={block.below}>{block.below}</option>
            )}
            {candidates.map((other) => (
              <option key={other.id} value={other.id}>Abaixo de {blockName(other, blocks)}</option>
            ))}
          </select>
        )}
      </Field>
      {block.below === undefined ? (
        <DraftField
          label="Célula"
          value={block.at ?? currentAddress}
          error={errorAt(".at")}
          validate={(text) => (parseAddress(text) ? undefined : "Use um endereço como A1 ou B3.")}
          normalize={(text) => text.trim().toUpperCase()}
          onCommit={(at) => onChange({ at })}
        />
      ) : (
        <Field label="Linhas vazias acima">
          {(props) => (
            <input
              {...props}
              type="number"
              min={0}
              max={1000}
              value={block.gap ?? 0}
              onFocus={merge.begin}
              onChange={(event) => {
                const gap = Math.trunc(Number(event.target.value));
                if (gap >= 0 && gap <= 1000) onChange({ below: block.below!, gap }, merge.current());
              }}
            />
          )}
        </Field>
      )}
    </>
  );
}
