import type { Block, SummaryBlock } from "@xlsx-copilot/core";

/** Posição de um bloco: em uma célula ou abaixo de outro bloco. */
export type BlockPosition = { at: string } | { below: string; gap?: number };

export type SummaryFunction = SummaryBlock["fn"];

export const FUNCTION_NAMES: Record<SummaryFunction, string> = {
  sum: "Soma",
  average: "Média",
  count: "Contagem",
  min: "Mínimo",
  max: "Máximo",
};

/** Rótulo sugerido na planilha, onde "Total" é mais comum do que "Soma". */
export const suggestedLabel = (fn: SummaryFunction): string => (fn === "sum" ? "Total" : FUNCTION_NAMES[fn]);

/** Nome de um bloco, para o usuário reconhecê-lo em listas. `blocks` são os da mesma aba. */
export function blockName(block: Block, blocks: readonly Block[]): string {
  switch (block.type) {
    case "text":
      return block.text.trim() || "Texto vazio";
    case "table":
      return `Tabela: ${block.columns.map(({ header, key }) => header || key).join(", ")}`;
    case "summary": {
      const table = blocks.find(({ id }) => id === tableIdOf(block));
      const column = table?.type === "table" ? table.columns.find(({ key }) => key === block.column) : undefined;
      return `${FUNCTION_NAMES[block.fn]} de ${column?.header || block.column}`;
    }
  }
}

/** Id da tabela que um resumo usa. A spec permite omitir quando é a de `below`. */
export function tableIdOf(summary: SummaryBlock): string | undefined {
  return summary.table ?? summary.below;
}

/** Muda a posição, removendo a anterior por completo. */
export function withPosition(block: Block, position: BlockPosition): Block {
  const { at: _at, below: _below, gap: _gap, ...rest } = pinTable(block);
  return { ...rest, ...position } as Block;
}

/** Escreve em `table` a tabela que estava implícita em `below`, antes de `below` mudar. */
function pinTable(block: Block): Block {
  if (block.type !== "summary") return block;
  const table = tableIdOf(block);
  return table === undefined ? block : { ...block, table };
}

/**
 * Remove um bloco. Os que estavam abaixo assumem o lugar dele, e os resumos de
 * uma tabela removida saem junto, porque não teriam o que calcular.
 */
export function deleteBlock(blocks: readonly Block[], index: number): Block[] {
  const removed = blocks[index]!;
  if (removed.type === "table") {
    const orphan = blocks.findIndex((block) => block.type === "summary" && tableIdOf(block) === removed.id);
    if (orphan >= 0) {
      const remaining = deleteBlock(blocks, orphan);
      return deleteBlock(remaining, remaining.findIndex(({ id }) => id === removed.id));
    }
  }
  return blocks.toSpliced(index, 1).map((block) => {
    if (block.below !== removed.id) return block;
    if (removed.below === undefined) return withPosition(block, { at: removed.at ?? "A1" });
    return { ...pinTable(block), below: removed.below };
  });
}

/** Diz se `id` depende da posição de `other`, direta ou indiretamente. */
export function dependsOn(blocks: readonly Block[], id: string, other: string): boolean {
  const seen = new Set<string>();
  const pending = [id];
  for (let current = pending.pop(); current !== undefined; current = pending.pop()) {
    if (current === other) return true;
    if (seen.has(current)) continue;
    seen.add(current);
    const block = blocks.find((candidate) => candidate.id === current);
    if (block?.below === undefined) continue;
    pending.push(block.below);
    // Um resumo também se alinha à tabela que resume.
    if (block.type === "summary" && block.table !== undefined) pending.push(block.table);
  }
  return false;
}
