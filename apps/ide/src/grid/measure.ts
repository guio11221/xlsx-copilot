// Criado no primeiro uso, para os módulos daqui poderem ser testados sem uma tela.
let context: CanvasRenderingContext2D | undefined;
const widths = new Map<string, number>();

/** Largura de um texto em pixels, para saber se ele cabe na célula. */
export function measureText(text: string, font: string): number {
  const key = `${font}|${text}`;
  let width = widths.get(key);
  if (width === undefined) {
    // Evita guardar para sempre tudo que já passou pela tela.
    if (widths.size > 20_000) widths.clear();
    context ??= document.createElement("canvas").getContext("2d")!;
    context.font = font;
    width = context.measureText(text).width;
    widths.set(key, width);
  }
  return width;
}
