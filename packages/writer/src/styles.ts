import type { CellRole, CellStyle, CompiledCell, RuleStyle } from "@xlsx-copilot/core";
import { escapeXml, HEADER, MAIN } from "./xml.ts";

type Side = NonNullable<CellStyle["borders"]>[number];

interface Line {
  style: string;
  color: string;
}

/** Aparência completa de uma célula, com cores em `#RRGGBB`. */
interface Look {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  font: string;
  size: number;
  color?: string;
  fill?: string;
  borders: Partial<Record<Side, Line>>;
  horizontal?: CellStyle["align"];
  vertical?: CellStyle["verticalAlign"];
  wrap?: boolean;
  numberFormat?: string;
}

// O nome é obrigatório em toda fonte: sem ele, cada programa escolhe uma, e
// as células com negrito ou cor sairiam com letra diferente das demais.
const BASE: Look = { font: "Calibri", size: 11, borders: {} };
const CHOSEN_BORDER: Line = { style: "thin", color: "#000000" };

/** Aparência de cada papel de célula. É o único lugar com cores e fontes do arquivo. */
const ROLE_LOOKS: Record<CellRole, Look> = {
  title: { ...BASE, bold: true, size: 16 },
  subtitle: { ...BASE, size: 12, color: "#595959" },
  note: { ...BASE, italic: true, size: 10, color: "#7F7F7F" },
  header: { ...BASE, bold: true, color: "#FFFFFF", fill: "#1F4E78", vertical: "middle" },
  data: { ...BASE, borders: { bottom: { style: "thin", color: "#BFBFBF" } } },
  summary: { ...BASE, bold: true },
  free: BASE,
};

/** Códigos que o formato já conhece pelo número. Os outros são numerados a partir de 164. */
const BUILT_IN_FORMATS = new Map([["General", 0], ["0%", 9], ["0.00%", 10], ["@", 49]]);
const FIRST_CUSTOM_FORMAT = 164;

/** Uma lista sem repetição, em que cada item é conhecido pela posição. */
class IndexedList {
  readonly #indexes = new Map<string, number>();

  constructor(...first: string[]) {
    for (const item of first) this.add(item);
  }

  add(xml: string): number {
    let index = this.#indexes.get(xml);
    if (index === undefined) this.#indexes.set(xml, (index = this.#indexes.size));
    return index;
  }

  xml(tag: string): string {
    return `<${tag} count="${this.#indexes.size}">${[...this.#indexes.keys()].join("")}</${tag}>`;
  }
}

/**
 * Os estilos usados no arquivo. Uma célula guarda só o número do seu, que por
 * sua vez combina fonte, fundo, borda e formato de número, cada um em uma lista.
 */
export class StyleTable {
  readonly #fonts = new IndexedList(fontXml(BASE));
  // O Excel reserva os dois primeiros fundos para ele e ignora o que estiver ali.
  readonly #fills = new IndexedList(`<fill><patternFill patternType="none"/></fill>`, `<fill><patternFill patternType="gray125"/></fill>`);
  readonly #borders = new IndexedList(borderXml({}));
  readonly #formats = new Map<string, number>();
  readonly #combined = new IndexedList(`<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`);
  readonly #known = new Map<string, number>();
  /** Aparências da formatação condicional, que trazem só o que muda. */
  readonly #differences = new IndexedList();

  /** O número do estilo de uma célula. */
  indexOf({ role, numberFormat, align, style }: Pick<CompiledCell, "role" | "numberFormat" | "align" | "style">): number {
    const key = `${role}|${align ?? ""}|${numberFormat ?? ""}|${style ? JSON.stringify(style) : ""}`;
    let index = this.#known.get(key);
    if (index === undefined) {
      const look: Look = { ...ROLE_LOOKS[role], ...(align && { horizontal: align }), ...(numberFormat !== undefined && { numberFormat }) };
      this.#known.set(key, (index = this.#add(style ? applyStyle(look, style) : look)));
    }
    return index;
  }

  /** O número da aparência que uma regra de formatação condicional aplica. */
  differenceOf({ bold, italic, underline, strike, color, fill }: RuleStyle): number {
    const flag = (tag: string, value: boolean | undefined) => (value === undefined ? "" : `<${tag}${value ? "" : ' val="0"'}/>`);
    const font =
      flag("b", bold) + flag("i", italic) + flag("strike", strike) +
      (underline === undefined ? "" : `<u${underline ? "" : ' val="none"'}/>`) +
      (color === undefined ? "" : `<color rgb="${argb(color)}"/>`);
    // Aqui o Excel lê a cor do fundo em `bgColor`, ao contrário dos estilos das células.
    const pattern = fill === undefined ? "" : `<fill><patternFill patternType="solid"><fgColor rgb="${argb(fill)}"/><bgColor rgb="${argb(fill)}"/></patternFill></fill>`;
    return this.#differences.add(`<dxf>${font && `<font>${font}</font>`}${pattern}</dxf>`);
  }

  #add(look: Look): number {
    const font = this.#fonts.add(fontXml(look));
    const fill = look.fill === undefined ? 0 : this.#fills.add(`<fill><patternFill patternType="solid"><fgColor rgb="${argb(look.fill)}"/><bgColor indexed="64"/></patternFill></fill>`);
    const border = this.#borders.add(borderXml(look.borders));
    const format = look.numberFormat === undefined ? 0 : this.#formatId(look.numberFormat);
    const alignment = alignmentXml(look);
    // Sem as marcas `apply`, alguns programas ignoram a parte correspondente.
    const attributes =
      `numFmtId="${format}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"` +
      `${format ? ' applyNumberFormat="1"' : ""}${font ? ' applyFont="1"' : ""}${fill ? ' applyFill="1"' : ""}${border ? ' applyBorder="1"' : ""}`;
    return this.#combined.add(alignment ? `<xf ${attributes} applyAlignment="1">${alignment}</xf>` : `<xf ${attributes}/>`);
  }

  #formatId(code: string): number {
    const known = BUILT_IN_FORMATS.get(code) ?? this.#formats.get(code);
    if (known !== undefined) return known;
    const id = FIRST_CUSTOM_FORMAT + this.#formats.size;
    this.#formats.set(code, id);
    return id;
  }

  /** Só está completo depois de gravar todas as abas. */
  xml(): string {
    const formats = [...this.#formats].map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`).join("");
    // A ordem é a exigida pelo formato.
    return (
      `${HEADER}<styleSheet xmlns="${MAIN}">` +
      (formats ? `<numFmts count="${this.#formats.size}">${formats}</numFmts>` : "") +
      this.#fonts.xml("fonts") +
      this.#fills.xml("fills") +
      this.#borders.xml("borders") +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      this.#combined.xml("cellXfs") +
      `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
      this.#differences.xml("dxfs") +
      `</styleSheet>`
    );
  }
}

/** Coloca por cima da aparência padrão só o que o usuário escolheu. */
function applyStyle(look: Look, style: CellStyle): Look {
  const { bold, italic, underline, strike, font, fontSize: size, color, fill, align: horizontal, verticalAlign: vertical, wrap, borders, borderLines = {} } = style;
  const chosen = { bold, italic, underline, strike, font, size, color, fill, horizontal, vertical, wrap };
  return {
    ...look,
    ...(Object.fromEntries(Object.entries(chosen).filter(([, value]) => value !== undefined)) as Partial<Look>),
    // As bordas escolhidas trocam as do papel, em vez de somar.
    ...(borders && { borders: Object.fromEntries(borders.map((side) => [side, { ...CHOSEN_BORDER, ...borderLines[side] }])) }),
  };
}

function fontXml({ bold, italic, strike, underline, size, color, font }: Look): string {
  return (
    `<font>${bold ? "<b/>" : ""}${italic ? "<i/>" : ""}${strike ? "<strike/>" : ""}${underline ? "<u/>" : ""}` +
    `<sz val="${size}"/>${color === undefined ? "" : `<color rgb="${argb(color)}"/>`}<name val="${escapeXml(font)}"/></font>`
  );
}

function borderXml(borders: Look["borders"]): string {
  const side = (name: Side) => {
    const line = borders[name];
    return line ? `<${name} style="${line.style}"><color rgb="${argb(line.color)}"/></${name}>` : `<${name}/>`;
  };
  return `<border>${side("left")}${side("right")}${side("top")}${side("bottom")}<diagonal/></border>`;
}

function alignmentXml({ horizontal, vertical, wrap }: Look): string {
  // O formato chama o meio de "center" também na vertical.
  const attributes = [horizontal && `horizontal="${horizontal}"`, vertical && `vertical="${vertical === "middle" ? "center" : vertical}"`, wrap && `wrapText="1"`].filter(Boolean);
  return attributes.length > 0 ? `<alignment ${attributes.join(" ")}/>` : "";
}

/** O arquivo usa ARGB, em que FF é totalmente opaco. */
function argb(color: string): string {
  return `FF${color.slice(1).toUpperCase()}`;
}
