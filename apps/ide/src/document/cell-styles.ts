import type { StyleChange } from "./style.ts";

/** Tudo que um estilo pronto troca. O que ele não citar volta ao padrão. */
const PLAIN: StyleChange = { bold: null, italic: null, underline: null, strike: null, color: null, fill: null, fontSize: null, borders: null, borderLines: null };

const style = (change: StyleChange): StyleChange => ({ ...PLAIN, ...change });
const tone = (fill: string, color: string) => style({ fill, color });
const accent = (fill: string) => style({ fill, color: "#FFFFFF", bold: true });

/** Os estilos prontos, por grupo. */
export const CELL_STYLES: { label: string; styles: Record<string, StyleChange> }[] = [
  {
    label: "Situação",
    styles: { Normal: PLAIN, Bom: tone("#D9EAD3", "#1E5C2E"), Atenção: tone("#FFF2CC", "#7A5600"), Ruim: tone("#F8D7D4", "#9C1C13"), Neutro: tone("#EDEDED", "#404040") },
  },
  {
    label: "Dados e cálculos",
    styles: {
      Entrada: style({ fill: "#FFF8E5", color: "#1F3F77", borders: ["top", "right", "bottom", "left"], borderLines: lines("thin", "#BF9000") }),
      Calculado: style({ fill: "#F2F2F2", bold: true, borders: ["top", "right", "bottom", "left"], borderLines: lines("thin", "#7F7F7F") }),
      Conferir: style({ color: "#C00000", italic: true, borders: ["bottom"], borderLines: { bottom: { style: "dotted", color: "#C00000" } } }),
      Observação: style({ color: "#7F7F7F", italic: true }),
      Total: style({ bold: true, borders: ["top", "bottom"], borderLines: { bottom: { style: "double" } } }),
    },
  },
  {
    label: "Títulos",
    styles: {
      "Título 1": style({ bold: true, fontSize: 18, color: "#1F4E78" }),
      "Título 2": style({ bold: true, fontSize: 14, color: "#1F4E78", borders: ["bottom"], borderLines: { bottom: { style: "medium", color: "#1F4E78" } } }),
      "Título 3": style({ bold: true, color: "#1F4E78", borders: ["bottom"], borderLines: { bottom: { color: "#9DC3E6" } } }),
      Cabeçalho: accent("#1F4E78"),
      Subtotal: style({ bold: true, fill: "#DDEBF7", borders: ["top"], borderLines: { top: { color: "#1F4E78" } } }),
    },
  },
  {
    label: "Cores",
    styles: { Verde: accent("#1B6E43"), Azul: accent("#2E75B6"), Laranja: accent("#C55A11"), Vinho: accent("#8C2F39"), Grafite: accent("#44546A") },
  },
];

function lines(stroke: "thin", color: string) {
  const line = { style: stroke, color };
  return { top: line, right: line, bottom: line, left: line };
}
