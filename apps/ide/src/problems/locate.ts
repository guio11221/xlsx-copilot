import { parseAddress, parseRange, parseRuleRange, type Position, type PreviewSheet, type WorkbookSpec } from "@xlsx-copilot/core";

/** Onde um problema está. `cell` é nulo se o bloco não pôde ser posicionado. */
export interface ProblemLocation {
  sheet: number;
  block: number | null;
  cell: Position | null;
}

/**
 * Converte o caminho de um problema, como `sheets[0].blocks[1].rows[2].preco`,
 * no lugar correspondente. Problemas de coluna apontam para o cabeçalho.
 */
export function locateProblem(path: string, spec: WorkbookSpec, sheets: readonly PreviewSheet[]): ProblemLocation {
  const free = /^sheets\[(\d+)\]\.cells\.([A-Z]+\d+)/.exec(path);
  if (free) return { sheet: Number(free[1]), block: null, cell: parseAddress(free[2]!) };

  const merge = /^sheets\[(\d+)\]\.merges\[(\d+)\]/.exec(path);
  if (merge) {
    const sheet = Number(merge[1]);
    const area = parseRange(spec.sheets[sheet]?.merges?.[Number(merge[2])] ?? "");
    return { sheet, block: null, cell: area && { row: area.top, col: area.left } };
  }

  const rule = /^sheets\[(\d+)\]\.(conditionalFormats|validations)\[(\d+)\]/.exec(path);
  if (rule) {
    const sheet = Number(rule[1]);
    const area = parseRuleRange(spec.sheets[sheet]?.[rule[2] as "conditionalFormats" | "validations"]?.[Number(rule[3])]?.range ?? "");
    return { sheet, block: null, cell: area && { row: area.top, col: area.left } };
  }

  const chart = /^sheets\[(\d+)\]\.charts\[(\d+)\]/.exec(path);
  if (chart) {
    const sheet = Number(chart[1]);
    return { sheet, block: null, cell: parseAddress(spec.sheets[sheet]?.charts?.[Number(chart[2])]?.at ?? "") };
  }

  const match = /^sheets\[(\d+)\](?:\.blocks\[(\d+)\](?:\.columns\[(\d+)\]|\.rows\[(\d+)\]\.(\w+))?)?/.exec(path);
  const sheet = Number(match?.[1] ?? 0);
  if (match?.[2] === undefined) return { sheet, block: null, cell: null };

  const index = Number(match[2]);
  const block = spec.sheets[sheet]?.blocks[index];
  const area = sheets[sheet]?.blocks.find((placed) => placed.index === index)?.areas.at(-1);
  if (!block || !area) return { sheet, block: index, cell: null };

  let cell: Position = { row: area.top, col: area.left };
  if (match[3] !== undefined) {
    cell = { row: area.top, col: area.left + Number(match[3]) };
  } else if (match[4] !== undefined && block.type === "table") {
    const column = block.columns.findIndex(({ key }) => key === match[5]);
    cell = { row: area.top + 1 + Number(match[4]), col: area.left + Math.max(column, 0) };
  }
  return { sheet, block: index, cell };
}
