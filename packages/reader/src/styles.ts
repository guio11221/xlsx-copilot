import type { CellStyle } from "@xlsx-copilot/core";
import { readNumberFormat, type ReadFormat } from "./number-format.ts";
import { child, isTrue, readXml, type Attributes, type XmlNode } from "./xml.ts";

/** A aparência de uma célula, já nos nossos termos. */
export interface ReadStyle {
  style?: CellStyle;
  number: ReadFormat;
  /** Tem bordas grossas ou coloridas, que não guardamos. */
  isSimplified: boolean;
}

export const DEFAULT_FONT_SIZE = 11;
export const DEFAULT_FONT = "Calibri";
/** O mesmo que o formato do documento aceita. Um nome estranho fica de fora. */
export const FONT_NAME = /^[\p{L}\p{N}][\p{L}\p{N} ._-]{0,30}$/u;
const HORIZONTAL: Record<string, CellStyle["align"]> = { left: "left", center: "center", centerContinuous: "center", right: "right" };
// Embaixo é o padrão do Excel, e por isso não precisa ser guardado.
const VERTICAL: Record<string, CellStyle["verticalAlign"]> = { top: "top", center: "middle" };
const SIDES = ["top", "right", "bottom", "left"] as const;

/** Lê `styles.xml`. A posição na lista é o número que as células citam. */
export function readStyles(source: string | null, theme: readonly string[]): ReadStyle[] {
  if (!source) return [];
  const formats = new Map<number, string>();
  const fonts: CellStyle[] = [];
  const fills: (string | undefined)[] = [];
  const borders: NonNullable<CellStyle["borders"]>[] = [];
  const simplifiedBorders = new Set<number>();
  const styles: ReadStyle[] = [];
  // As mesmas marcas aparecem em outras partes do arquivo, como na formatação condicional.
  let section = "";
  let isSolid = false;

  readXml(source, {
    open(name, attributes) {
      if (["numFmts", "fonts", "fills", "borders", "cellXfs", "cellStyleXfs", "dxfs"].includes(name)) section = name;
      else if (section === "numFmts" && name === "numFmt") {
        const { numFmtId, formatCode = "" } = attributes();
        formats.set(Number(numFmtId), formatCode);
      } else if (section === "fonts") {
        if (name === "font") fonts.push({});
        else readFont(fonts.at(-1)!, name, attributes(), theme);
      } else if (section === "fills") {
        if (name === "fill") {
          fills.push(undefined);
          isSolid = false;
        } else if (name === "patternFill") isSolid = attributes().patternType === "solid";
        else if (name === "fgColor" && isSolid) fills[fills.length - 1] = readColor(attributes(), theme);
      } else if (section === "borders") {
        if (name === "border") borders.push([]);
        const side = SIDES.find((side) => side === name);
        const { style = "none" } = side ? attributes() : {};
        if (side && style !== "none") {
          borders.at(-1)!.push(side);
          if (style !== "thin") simplifiedBorders.add(borders.length - 1);
        }
        if (name === "color" && (readColor(attributes(), theme) ?? "#000000") !== "#000000") simplifiedBorders.add(borders.length - 1);
      } else if (section === "cellXfs" && name === "xf") {
        const { numFmtId, fontId, fillId, borderId } = attributes();
        const fill = fills[Number(fillId)];
        const sides = borders[Number(borderId)] ?? [];
        const style: CellStyle = { ...fonts[Number(fontId)], ...(fill && { fill }), ...(sides.length > 0 && { borders: sides }) };
        styles.push({ ...(Object.keys(style).length > 0 && { style }), number: readNumberFormat(Number(numFmtId), formats), isSimplified: simplifiedBorders.has(Number(borderId)) });
      } else if (section === "cellXfs" && name === "alignment") {
        const { horizontal = "", vertical = "", wrapText } = attributes();
        const current = styles.at(-1);
        const align = HORIZONTAL[horizontal];
        if (current && align) current.style = { ...current.style, align };
        const verticalAlign = VERTICAL[vertical];
        if (current && verticalAlign) current.style = { ...current.style, verticalAlign };
        if (current && isTrue(wrapText)) current.style = { ...current.style, wrap: true };
      }
    },
    close(name) {
      if (name === section) section = "";
    },
  });
  return styles;
}

function readFont(font: CellStyle, name: string, attributes: Attributes, theme: readonly string[]): void {
  const { val } = attributes;
  // A marca sozinha, como <b/>, já significa ligado.
  const isOn = val === undefined || isTrue(val);
  if (name === "b" && isOn) font.bold = true;
  if (name === "i" && isOn) font.italic = true;
  if (name === "strike" && isOn) font.strike = true;
  if (name === "name" && val !== undefined && val !== DEFAULT_FONT && FONT_NAME.test(val)) font.font = val;
  if (name === "u" && val !== "none") font.underline = true;
  if (name === "sz") {
    const size = Math.min(Math.max(Number(val), 6), 96);
    if (Number.isFinite(size) && size !== DEFAULT_FONT_SIZE) font.fontSize = size;
  }
  if (name === "color") {
    const color = readColor(attributes, theme);
    if (color && color !== "#000000") font.color = color;
  }
}

/** Cores fixas do Excel 97, ainda citadas pelo número. Começam no 8; as 8 primeiras as repetem. */
const INDEXED = (
  "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 " +
  "9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF " +
  "00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 " +
  "003366 339966 003300 333300 993300 993366 333399 333333"
).split(" ");

export function readColor({ rgb, theme: themeIndex, indexed, tint }: Attributes, theme: readonly string[]): string | undefined {
  let color: string | undefined;
  if (rgb !== undefined) color = rgb.slice(-6);
  else if (themeIndex !== undefined) color = theme[Number(themeIndex)];
  else if (indexed !== undefined) color = INDEXED[Number(indexed) < 8 ? Number(indexed) : Number(indexed) - 8];
  if (!color || !/^[0-9A-Fa-f]{6}$/.test(color)) return undefined;
  return `#${tint ? applyTint(color, Number(tint)) : color.toUpperCase()}`;
}

/** Lê a cor de um preenchimento de gráfico, que cita o tema pelo nome e a ajusta por porcentagens. */
export function readDrawingColor(fill: XmlNode, theme: readonly string[]): string | undefined {
  const node = fill.children.find(({ name }) => name === "srgbClr" || name === "schemeClr" || name === "sysClr");
  if (!node) return undefined;
  const { val = "", lastClr } = node.attributes;
  const color = node.name === "schemeClr" ? theme[THEME_NAMES.findIndex((names) => names.includes(val))] : (lastClr ?? val);
  if (!color || !/^[0-9A-Fa-f]{6}$/.test(color)) return undefined;
  const percent = (name: string, standard: number) => Number(child(node, name)?.attributes.val ?? standard) / 100_000;
  return `#${changeLight(color, (light) => light * percent("lumMod", 100_000) + percent("lumOff", 0))}`;
}

/** Nomes das cores do tema nos desenhos, na mesma ordem de `readTheme`. */
const THEME_NAMES = [["bg1", "lt1"], ["tx1", "dk1"], ["bg2", "lt2"], ["tx2", "dk2"], ["accent1"], ["accent2"], ["accent3"], ["accent4"], ["accent5"], ["accent6"], ["hlink"], ["folHlink"]];

/** Clareia (positivo) ou escurece (negativo) uma cor, mantendo o tom, como o Excel. */
const applyTint = (color: string, tint: number): string => changeLight(color, (light) => (tint < 0 ? light * (1 + tint) : light + (1 - light) * tint));

/** Troca a luminosidade de uma cor sem mudar o tom. */
function changeLight(color: string, change: (light: number) => number): string {
  const rgb = [0, 2, 4].map((offset) => parseInt(color.slice(offset, offset + 2), 16) / 255);
  const [max, min] = [Math.max(...rgb), Math.min(...rgb)];
  const light = (max + min) / 2;
  const target = Math.min(Math.max(change(light), 0), 1);
  // Em HSL, só a luminosidade muda. Isto equivale a esticar as cores em volta dela.
  const range = (value: number) => 1 - Math.abs(2 * value - 1);
  const scale = range(light) === 0 ? 0 : range(target) / range(light);
  return rgb
    .map((channel) => Math.round(Math.min(Math.max(target + (channel - light) * scale, 0), 1) * 255).toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase();
}

/** Cores do tema na ordem em que as células as citam, que troca os dois primeiros pares. */
export function readTheme(source: string | null): string[] {
  const colors = new Map<string, string>();
  let slot = "";
  if (source) {
    readXml(source, {
      open(name, attributes) {
        if (/^(dk[12]|lt[12]|accent[1-6]|hlink|folHlink)$/.test(name)) slot = name;
        if (!slot || colors.has(slot)) return;
        if (name === "srgbClr") colors.set(slot, attributes().val ?? "");
        if (name === "sysClr") colors.set(slot, attributes().lastClr ?? "");
      },
      close(name) {
        if (name === slot) slot = "";
      },
    });
  }
  const office = { lt1: "FFFFFF", dk1: "000000", lt2: "E7E6E6", dk2: "44546A", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" };
  return Object.entries(office).map(([name, standard]) => colors.get(name) ?? standard);
}
