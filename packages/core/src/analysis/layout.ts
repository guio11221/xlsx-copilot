import type { Block, PathSegment, SheetSpec, SummaryBlock, TableBlock } from "@xlsx-copilot/spec";
import { formatAddress, parseAddress, type Area, type Position } from "../excel/address.ts";
import { EXCEL } from "../excel/limits.ts";
import type { ProblemList } from "../problem-list.ts";
import type { SummaryTarget } from "./summary.ts";

/** Onde um bloco ficou na planilha. */
export type Placement = (
  | { type: "text" | "table"; origin: Position }
  | { type: "summary"; value: Position; label: Position | null }
) & {
  /** Células ocupadas. Um resumo com rótulo ocupa duas, que podem estar separadas. */
  areas: Area[];
};

/** Os ids não aparecem na IDE, então as mensagens citam o tipo do bloco. */
const BLOCK_NAMES: Record<Block["type"], string> = { text: "um texto", table: "uma tabela", summary: "um resumo" };

/** Uma tabela sem linhas reserva uma linha vazia, para o resumo ter o que somar. */
export function tableRowCount(table: TableBlock): number {
  return Math.max(table.rows.length, 1);
}

/**
 * Calcula a posição de cada bloco e confere se cabem sem se sobrepor.
 *
 * Um bloco com problema fica fora do resultado, e os que dependem dele também,
 * mas só o primeiro gera erro: os outros seriam consequência.
 */
export function layoutSheet(
  sheet: SheetSpec,
  targets: ReadonlyMap<SummaryBlock, SummaryTarget>,
  sheetPath: readonly PathSegment[],
  problems: ProblemList,
): Map<Block, Placement> {
  const byId = new Map(sheet.blocks.map((block) => [block.id, block]));
  const pathOf = new Map<Block, PathSegment[]>(
    sheet.blocks.map((block, index) => [block, [...sheetPath, "blocks", index]]),
  );
  // `null` marca um bloco que já foi visto e não pôde ser posicionado.
  const placed = new Map<Block, Placement | null>();

  /** Blocos que precisam estar posicionados antes deste. */
  const dependenciesOf = (block: Block): Block[] => {
    if (block.at !== undefined) return [];
    const above = block.below === undefined ? undefined : byId.get(block.below);
    // O resumo se alinha à tabela, que pode não ser o bloco de `below`.
    const table = block.type === "summary" ? targets.get(block)?.table : undefined;
    return [above, table].filter((other) => other !== undefined);
  };

  for (const start of sheet.blocks) {
    // Busca em profundidade com pilha própria: uma corrente longa de `below`
    // poderia estourar a pilha do JavaScript se fosse recursiva.
    const stack: Block[] = [start];
    for (let block = stack.at(-1); block; block = stack.at(-1)) {
      if (placed.has(block)) {
        stack.pop();
        continue;
      }
      const missing = dependenciesOf(block).find((other) => !placed.has(other));
      if (!missing) {
        const above = block.below === undefined ? undefined : byId.get(block.below);
        placed.set(block, placeBlock(block, above && placed.get(above), above !== undefined));
      } else if (stack.includes(missing)) {
        const path = [...pathOf.get(missing)!, "below"];
        problems.add("BLOCK_CIRCULAR_REFERENCE", path, "A posição deste bloco acaba dependendo dele mesmo.");
        stack.slice(stack.indexOf(missing)).forEach((other) => placed.set(other, null));
      } else {
        stack.push(missing);
      }
    }
  }

  function placeBlock(block: Block, above: Placement | null | undefined, aboveExists: boolean): Placement | null {
    const path = pathOf.get(block)!;
    if ((block.at === undefined) === (block.below === undefined)) {
      problems.add("BLOCK_POSITION_INVALID", path, 'Informe a posição com "at" ou com "below", mas não com os dois.');
      return null;
    }

    let start: Position;
    if (block.at !== undefined) {
      const position = parseAddress(block.at);
      if (!position) {
        problems.add("BLOCK_POSITION_INVALID", [...path, "at"], `"${block.at}" não é um endereço válido, como A1 ou B3.`);
        return null;
      }
      start = position;
    } else {
      if (!aboveExists) {
        problems.add("BLOCK_UNKNOWN_REFERENCE", [...path, "below"], `Não existe um bloco com o id "${block.below}" nesta aba.`);
        return null;
      }
      if (!above) return null;
      start = {
        row: Math.max(...above.areas.map((area) => area.bottom)) + 1 + (block.gap ?? 0),
        col: Math.min(...above.areas.map((area) => area.left)),
      };
    }

    const result = block.type === "summary" ? placeSummary(block, start) : placeSimple(block, start);
    if (!result) return null;
    if (result.areas.some((area) => area.bottom > EXCEL.maxRows || area.right > EXCEL.maxColumns)) {
      const message = `Este bloco passa do limite do Excel (${EXCEL.maxRows} linhas e ${EXCEL.maxColumns} colunas).`;
      problems.add("BLOCK_OUT_OF_SHEET", path, message);
      return null;
    }
    return result;
  }

  function placeSimple(block: Exclude<Block, SummaryBlock>, origin: Position): Placement {
    const isTable = block.type === "table";
    const area: Area = {
      top: origin.row,
      left: origin.col,
      // O cabeçalho ocupa a linha de origem, e os dados vêm abaixo.
      bottom: origin.row + (isTable ? tableRowCount(block) : 0),
      right: origin.col + (isTable ? block.columns.length - 1 : 0),
    };
    return { type: block.type, origin, areas: [area] };
  }

  /**
   * Com `at`, o rótulo fica no endereço e o valor à direita. Com `below`, o
   * valor se alinha à coluna que ele resume, e o rótulo à primeira da tabela.
   */
  function placeSummary(block: SummaryBlock, start: Position): Placement | null {
    const target = targets.get(block);
    if (!target) return null;
    const hasLabel = block.label !== undefined;
    let label: Position | null;
    let value: Position;

    if (block.at !== undefined) {
      label = hasLabel ? start : null;
      value = hasLabel ? { row: start.row, col: start.col + 1 } : start;
    } else {
      const table = placed.get(target.table);
      if (table?.type !== "table") return null;
      const tableLeft = table.origin.col;
      if (hasLabel && target.columnIndex === 0) {
        const message = "Não há espaço para o rótulo: o valor já ocupa a primeira coluna da tabela. Remova o rótulo ou use \"at\".";
        problems.add("SUMMARY_LABEL_NO_SPACE", [...pathOf.get(block)!, "label"], message);
        return null;
      }
      label = hasLabel ? { row: start.row, col: tableLeft } : null;
      value = { row: start.row, col: tableLeft + target.columnIndex };
    }

    const areas = [label, value].filter((cell) => cell !== null).map(cellArea);
    return { type: "summary", value, label, areas };
  }

  const result = new Map<Block, Placement>();
  const occupied: { block: Block; area: Area }[] = [];
  for (const block of sheet.blocks) {
    const position = placed.get(block);
    if (!position) continue;
    result.set(block, position);
    const collision = occupied.find((other) => position.areas.some((area) => overlaps(area, other.area)));
    if (collision) {
      const cell = position.areas.find((area) => overlaps(area, collision.area))!;
      const address = formatAddress({
        row: Math.max(cell.top, collision.area.top),
        col: Math.max(cell.left, collision.area.left),
      });
      const message = `Este bloco fica por cima de ${BLOCK_NAMES[collision.block.type]} na célula ${address}.`;
      problems.add("BLOCK_OVERLAP", pathOf.get(block)!, message);
    }
    occupied.push(...position.areas.map((area) => ({ block, area })));
  }
  return result;
}

function cellArea({ row, col }: Position): Area {
  return { top: row, left: col, bottom: row, right: col };
}

export function overlaps(a: Area, b: Area): boolean {
  return a.left <= b.right && b.left <= a.right && a.top <= b.bottom && b.top <= a.bottom;
}
