import type { CellStyle, FreeCell } from "@xlsx-copilot/core";

/** Mudança de aparência. `null` volta ao padrão. */
export type StyleChange = { [K in keyof CellStyle]?: CellStyle[K] | null };

export function mergeStyle(style: CellStyle | undefined, change: StyleChange): CellStyle | undefined {
  const merged = { ...style, ...change };
  const kept = Object.entries(merged).filter(([, value]) => value !== null && value !== undefined);
  return kept.length === 0 ? undefined : (Object.fromEntries(kept) as CellStyle);
}

/** Troca o estilo de uma célula livre, removendo o campo quando ele fica vazio. */
export function withStyle(cell: FreeCell, style: CellStyle | undefined): FreeCell {
  const { style: _previous, ...rest } = cell;
  return style ? { ...rest, style } : rest;
}

type Side = NonNullable<CellStyle["borders"]>[number];
/** O traçado de uma borda. O que faltar é uma linha fina e preta. */
export type BorderLine = NonNullable<NonNullable<CellStyle["borderLines"]>[Side]>;
export type BorderKind = "all" | "outer" | "inner" | Side | "none";

/** Os lados de uma célula que uma escolha de bordas desenha. `edges` diz em quais pontas da seleção ela está. */
export function bordersOf(kind: BorderKind, edges: Record<Side, boolean>): Side[] {
  return (["top", "right", "bottom", "left"] as const).filter(
    (side) => kind === "all" || (kind === "inner" && !edges[side]) || ((kind === "outer" || kind === side) && edges[side]),
  );
}

export function withBorders(style: CellStyle | undefined, sides: readonly Side[], { style: stroke = "thin", color = "#000000" }: BorderLine): StyleChange {
  const borders = [...new Set([...(style?.borders ?? []), ...sides])];
  const line: BorderLine = { ...(stroke !== "thin" && { style: stroke }), ...(color !== "#000000" && { color }) };
  const lines = { ...style?.borderLines };
  for (const side of sides) {
    if (Object.keys(line).length > 0) lines[side] = line;
    else delete lines[side];
  }
  return { borders, borderLines: Object.keys(lines).length > 0 ? lines : null };
}

/** Tira uma borda. Em um bloco, a lista vazia fica, para a borda padrão dele não voltar. */
export function withoutBorder(style: CellStyle, side: Side, inBlock: boolean): CellStyle | undefined {
  const borders = (style.borders ?? []).filter((other) => other !== side);
  const { [side]: _removed, ...lines } = style.borderLines ?? {};
  return mergeStyle(style, { borders: borders.length > 0 || inBlock ? borders : null, borderLines: Object.keys(lines).length > 0 ? lines : null });
}

export function isEmptyCell(cell: FreeCell): boolean {
  return Object.keys(cell).length === 0;
}
