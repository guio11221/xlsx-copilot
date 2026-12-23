import { describe, expect, it } from "vitest";
import { readSpreadsheet } from "../src/index.ts";
import { brt, buildXlsb, f64, u16, u32, u8, utf16, wide } from "./binary.ts";

const row = (index: number, { height = 300, flags = 0 } = {}) => brt(0, u32(index), u32(0), u16(height), u8(0), u8(flags), u8(0), u32(1), u32(0), u32(5));
const at = (col: number, style = 0) => [...u32(col), ...u32(style)];
const formula = (...tokens: number[][]) => [...u32(tokens.flat().length), ...tokens.flat(), ...u32(0)];
const REL = 0xc000;
const ref = (r: number, c: number, flags = REL) => [0x44, ...u32(r), ...u16(c | flags)];
const area = (top: number, bottom: number, left: number, right: number, flags = REL) => [0x25, ...u32(top), ...u32(bottom), ...u16(left | flags), ...u16(right | flags)];
const num = (value: number, col: number, ...tokens: number[][]) => brt(9, at(col), f64(value), u16(0), formula(...tokens));
/** Cor pelo valor, e a cor automática. */
const rgb = (r: number, g: number, b: number) => [0x05, 0xff, ...u16(0), r, g, b, 0xff];
const AUTO = [0x01, 0, ...u16(0), 0, 0, 0, 0xff];
const font = (name: string, { height = 220, flags = 0, weight = 400, color = AUTO } = {}) => brt(43, u16(height), u16(flags), u16(weight), u16(0), [0, 0, 0, 0], color, [0], wide(name));
const fill = (pattern: number, color = AUTO) => brt(45, u32(pattern), color, AUTO, u32(0), new Uint8Array(40), u32(0));
const border = (line: number) => brt(46, [0], ...Array.from({ length: 5 }, (_, index) => [index === 0 ? line : 0, 0, ...AUTO]));
const xf = (parent: number, format: number, look = 0, flags = 0x10) => brt(47, u16(parent), u16(format), u16(look), u16(look === 0 ? 0 : look + 1), u16(look), [0, 0], u16(flags), u16(0));

const STYLES = [
  brt(615, u32(1)), brt(44, u16(170), wide('"R$" #,##0.00')), brt(616),
  brt(611, u32(2)), font("Calibri"), font("Arial", { height: 280, flags: 2, weight: 700, color: rgb(0xff, 0, 0) }), brt(612),
  brt(603, u32(3)), fill(0), fill(17), fill(1, rgb(0xdd, 0xeb, 0xf7)), brt(604),
  brt(613, u32(2)), border(0), border(1), brt(614),
  brt(626, u32(1)), xf(0xffff, 0), brt(627),
  brt(617, u32(4)), xf(0, 0), xf(0, 170), xf(0, 14), xf(0, 0, 1, 0b1001010), brt(618),
];

export const example = () =>
  buildXlsb({
    styles: STYLES,
    strings: ["Olá, ação", "日本"],
    // Este arquivo, com uma ligação para cada aba, e um nome que aponta para a segunda.
    workbook: [
      brt(353), brt(357), brt(362, u32(2), u32(0), u32(0), u32(0), u32(0), u32(1), u32(1)), brt(354),
      brt(39, u32(0), u8(0), u32(0xffffffff), wide("Taxa"), formula([0x3a, ...u16(1), ...u32(0), ...u16(1)]), u32(0xffffffff)),
    ],
    sheets: [
      {
        name: "Dados",
        records: [
          brt(148, u32(0), u32(9), u32(0), u32(4)),
          brt(133), brt(137, u16(0x39c), u32(0), u32(0), u32(0), u8(64), u8(0), u16(0), u16(100), u16(0), u16(0), u16(0), u32(0)),
          brt(151, f64(1), f64(2), u32(2), u32(1), u32(0), u8(1)), brt(138), brt(134),
          brt(390), brt(60, u32(0), u32(0), u32(20 * 256), u32(0), u16(2)), brt(391),
          brt(145),
          row(0), brt(7, at(0), u32(0)), brt(7, at(1), u32(1)), brt(6, at(2), wide("solto")),
          row(1), brt(2, at(0), u32((10 << 2) | 2)), brt(5, at(1, 1), f64(2.5)), brt(2, at(2, 2), u32((46379 << 2) | 2)), brt(4, at(3), u8(1)), brt(3, at(4), u8(0x2a)),
          row(2, { height: 600, flags: 0x20 }), brt(2, at(0), u32((1234 << 2) | 3)), brt(7, at(1, 3), u32(0)),
          row(3), num(22.34, 0, area(1, 2, 0, 0), [0x19, 0x10, ...u16(0)]),
          num(25, 1, ref(1, 0), ref(1, 1, 0), [0x05]),
          num(70, 2, ref(1, 0), [0x23, ...u32(1)], [0x05]),
          brt(8, at(3), wide("sim"), u16(0), formula(ref(1, 0), [0x1e, ...u16(5)], [0x0d], [0x17, ...u16(3), ...utf16("sim")], [0x17, ...u16(3), ...utf16('n"o')], [0x42, 3, ...u16(1)])),
          // Uma fórmula escrita uma vez e repetida nas três linhas: a célula de cima vezes 2.
          ...[4, 5, 6].flatMap((r) => [
            row(r),
            brt(9, at(0), f64(22.34 * 2 ** (r - 3)), u16(0), u32(5), [0x01, ...u32(4)], u32(4), u32(0)),
            ...(r === 4 ? [brt(427, u32(4), u32(6), u32(0), u32(0), formula([0x4c, ...u32(0xfffff), ...u16(REL)], [0x1e, ...u16(2)], [0x05]))] : []),
          ]),
          row(9), num(7, 0, [0x5a, ...u16(1), ...u32(0), ...u16(1 | REL)]),
          brt(146),
          brt(177, u32(1)), brt(176, u32(0), u32(0), u32(3), u32(4)), brt(178),
        ],
      },
      { name: "Outra aba", records: [brt(148, u32(0), u32(0), u32(1), u32(1)), brt(145), row(0), brt(5, at(1), f64(7)), brt(146)] },
    ],
  });

describe(".xlsb", () => {
  it("lê valores, estilos e fórmulas", async () => {
    const { spec, losses } = await readSpreadsheet(await example());
    expect(losses.map(({ code }) => code)).toEqual(["errorValue"]);
    expect(spec.sheets.map(({ name }) => name)).toEqual(["Dados", "Outra aba"]);
    expect(spec.sheets[0]).toMatchObject({ frozen: { rows: 2, cols: 1 }, merges: ["D1:E1"], columnWidths: { A: 20 }, rowHeights: { 3: 30 } });
    expect(spec.sheets[0]!.cells).toEqual({
      A1: { value: "Olá, ação" }, B1: { value: "日本" }, C1: { value: "solto" },
      A2: { value: 10 }, B2: { value: 2.5, format: { type: "currency", currency: "BRL", decimals: 2 } }, C2: { value: "2026-12-23", format: { type: "date" } }, D2: { value: true }, E2: { value: "#N/A" },
      A3: { value: 12.34 },
      B3: { value: "Olá, ação", style: { bold: true, italic: true, font: "Arial", fontSize: 14, color: "#FF0000", fill: "#DDEBF7", borders: ["top"], align: "center", verticalAlign: "middle", wrap: true } },
      A4: { formula: "SUM(A2:A3)" }, B4: { formula: "A2*$B$2" }, C4: { formula: "A2*'Outra aba'!$B$1" }, D4: { formula: 'IF(A2>5,"sim","n""o")' },
      A5: { formula: "A4*2" }, A6: { formula: "A5*2" }, A7: { formula: "A6*2" },
      A10: { formula: "'Outra aba'!B1" },
    });
  });

  it("recusa um arquivo cortado", async () => {
    await expect(readSpreadsheet(await buildXlsb({ sheets: [{ name: "A", records: [brt(145), row(0), brt(5, u32(0))] }] }))).rejects.toThrow(/danificado/);
  });
});
