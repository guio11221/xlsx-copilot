import { describe, expect, it } from "vitest";
import { readSpreadsheet } from "../src/index.ts";
import { buildCompound, buildXls, f64, latin1, record, u16, u32, u8, utf16, xf, type XlsSheet } from "./binary.ts";

const REL = 0xc000;
const num = (row: number, col: number, value: number, style = 0) => record(0x0203, u16(row), u16(col), u16(style), f64(value));
const formulaAs = (row: number, col: number, result: number[], ...tokens: number[][]) =>
  record(0x06, u16(row), u16(col), u16(0), result, u16(0), u32(0), u16(tokens.flat().length), tokens.flat());
const formula = (row: number, col: number, value: number, ...tokens: number[][]) => formulaAs(row, col, f64(value), ...tokens);
const ref = (row: number, col: number, flags = REL) => [0x44, ...u16(row), ...u16(col | flags)];
const area = (top: number, bottom: number, left: number, right: number, flags = REL) => [0x25, ...u16(top), ...u16(bottom), ...u16(left | flags), ...u16(right | flags)];
const label = (row: number, col: number, text: string, style = 0) => record(0x0204, u16(row), u16(col), u16(style), u16(text.length), u8(1), utf16(text));

const read = async (sheet: Partial<XlsSheet>, globals?: Uint8Array[]) => {
  const { spec, losses } = await readSpreadsheet(buildXls([{ name: "Plan1", records: [], ...sheet }, { name: "Config", records: [num(0, 1, 2)] }], globals));
  return { ...spec.sheets[0]!, losses: losses.map(({ code }) => code) };
};

/** Liga a posição 0 à segunda aba, e a 1 às duas de uma vez. */
const LINKS = [record(0x01ae, u16(2), u16(0x0401)), record(0x17, u16(2), u16(0), u16(1), u16(1), u16(0), u16(0), u16(1))];
const name = (text: string, tokens: number[], sheet = 0) => record(0x18, u16(0), u8(0), u8(text.length), u16(tokens.length), u16(0), u16(sheet), u32(0), u8(0), latin1(text), tokens);

describe(".xls", () => {
  it("lê os tipos de célula", async () => {
    const { cells, losses } = await read({
      records: [
        num(0, 0, 1.5),
        record(0x027e, u16(0), u16(1), u16(0), u32((1234 << 2) | 3)),
        record(0xbd, u16(0), u16(2), u16(0), u32((-5 << 2) | 2), u16(0), u32((7 << 2) | 2), u16(3)),
        label(1, 0, "ação 日本"),
        record(0x0205, u16(1), u16(1), u16(0), u8(1), u8(0)),
        record(0x0205, u16(1), u16(2), u16(0), u8(0x07), u8(1)),
        record(0xfd, u16(1), u16(3), u16(0), u32(1)),
      ],
    }, [xf(), record(0xfc, u32(2), u32(2), [...u16(1), 0, ...latin1("a")], [...u16(3), 8, ...u16(1), ...latin1("rom"), ...u32(0)])]);
    expect(cells).toEqual({ A1: { value: 1.5 }, B1: { value: 12.34 }, C1: { value: -5 }, D1: { value: 7 }, A2: { value: "ação 日本" }, B2: { value: true }, C2: { value: "#DIV/0!" }, D2: { value: "rom" } });
    expect(losses).toEqual(["errorValue", "richText"]);
  });

  it("junta um texto dividido em dois registros, que troca de codificação no meio", async () => {
    const { cells } = await read({ records: [record(0xfd, u16(0), u16(0), u16(0), u32(0)), record(0xfd, u16(0), u16(1), u16(0), u32(1))] }, [
      xf(), record(0xfc, u32(2), u32(2), [...u16(6), 0, ...latin1("abc")]), record(0x3c, u8(1), utf16("çãé"), [...u16(3), 0, ...latin1("fim")]),
    ]);
    expect(cells).toEqual({ A1: { value: "abcçãé" }, B1: { value: "fim" } });
  });

  it("escreve as fórmulas como texto", async () => {
    const TEXT = [0, 0, 0, 0, 0, 0, 0xff, 0xff];
    const { cells, losses } = await read({
      records: [
        num(0, 0, 10), num(1, 0, 4), num(2, 0, 1),
        formula(0, 1, 15, area(0, 2, 0, 0), [0x19, 0x10, ...u16(0)]),
        formula(1, 1, 28, [0x1e, ...u16(2)], ref(0, 0), ref(1, 0, 0), [0x03], [0x15], [0x05]),
        formula(2, 1, 20, ref(0, 0), [0x5a, ...u16(0), ...u16(0), ...u16(1)], [0x05]),
        formulaAs(3, 1, TEXT, ref(0, 0), [0x17, 1, 0, ...latin1("x")], [0x08]), record(0x0207, u16(3), u8(0), latin1("10x")),
        formula(4, 1, 3.33, ref(0, 0), [0x1e, ...u16(3)], [0x06], [0x1e, ...u16(2)], [0x21, ...u16(27)]),
        formula(5, 1, 15, area(0, 65_535, 0, 0, REL), [0x19, 0x10, ...u16(0)]),
        // A mesma conta nas três linhas, escrita só na primeira.
        ...[0, 1, 2].flatMap((row) => [formula(row, 2, [20, 8, 2][row]!, [0x01, ...u16(0), ...u16(2)]), ...(row === 0 ? [record(0x04bc, u16(0), u16(2), [2, 2], u16(3), u16(9), [0x4c, ...u16(0), ...u16(0xfe | REL), 0x1e, ...u16(2), 0x05])] : [])]),
        // Uma soma de várias abas não tem como ser escrita aqui.
        formula(6, 1, 99, [0x3b, ...u16(1), ...u16(0), ...u16(1), ...u16(0), ...u16(0)], [0x19, 0x10, ...u16(0)]),
      ],
    }, [xf(), ...LINKS]);
    expect(cells).toMatchObject({
      B1: { formula: "SUM(A1:A3)" }, B2: { formula: "2*(A1+$A$2)" }, B3: { formula: "A1*Config!$B$1" }, B4: { formula: 'A1&"x"' }, B5: { formula: "ROUND(A1/3,2)" }, B6: { formula: "SUM(A$1:A$1048576)" },
      C1: { formula: "A1*2" }, C2: { formula: "A2*2" }, C3: { formula: "A3*2" }, B7: { value: 99 },
    });
    expect(losses).toEqual(["formulaOther"]);
  });

  it("troca os nomes definidos pelo que eles valem", async () => {
    const { cells, losses } = await read({ records: [num(0, 0, 10), formula(1, 0, 20, ref(0, 0), [0x23, ...u32(1)], [0x05]), formula(2, 0, 30, ref(0, 0), [0x23, ...u32(2)], [0x05])] }, [
      xf(), ...LINKS, name("Taxa", [0x3a, ...u16(0), ...u16(0), ...u16(1)]), name("Conta", [0x3a, ...u16(0), ...u16(0), ...u16(1), 0x1e, ...u16(1), 0x03]),
    ]);
    expect(cells).toMatchObject({ A2: { formula: "A1*Config!$B$1" }, A3: { formula: "A1*(Config!$B$1+1)" } });
    expect(losses).toEqual([]);
  });

  it("lê estilos, com a paleta do arquivo e as cores exatas", async () => {
    const { cells, losses } = await read({ records: [num(0, 0, 46379, 1), num(0, 1, 5, 2), num(0, 2, 5, 3)] }, [
      record(0x92, u16(2), [1, 2, 3, 0], [0xaa, 0xbb, 0xcc, 0]),
      xf(), xf(14), xf(0, { alignment: 0b0001_1010, sides: 0x0011, others: 1 << 26, fill: 9 }), xf(0, { others: 1 << 26, fill: 9 }),
      record(0x087d, new Uint8Array(14), u16(3), u16(0), u16(1), u16(4), u16(20), u16(2), u16(0), [0x12, 0x34, 0x56, 0xff], new Uint8Array(8)),
    ]);
    expect(cells).toEqual({
      A1: { value: "2026-12-23", format: { type: "date" } },
      B1: { value: 5, style: { fill: "#AABBCC", borders: ["left", "right"], align: "center", verticalAlign: "middle", wrap: true } },
      C1: { value: 5, style: { fill: "#123456" } },
    });
    expect(losses).toEqual([]);
  });

  it("conta as datas a partir de 1904 quando o arquivo pede", async () => {
    const { cells } = await read({ records: [num(0, 0, 46379 - 1462, 1)] }, [record(0x22, u16(1)), xf(), xf(14)]);
    expect(cells).toEqual({ A1: { value: "2026-12-23", format: { type: "date" } } });
  });

  it("lê mesclas, tamanhos e painéis congelados", async () => {
    const view = (flags: number) => [record(0x023e, u16(flags), u16(0), u16(0), new Uint8Array(12)), record(0x41, u16(1), u16(3), u16(3), u16(1), [0, 0])];
    const records = [label(0, 0, "Título"), num(3, 4, 1), record(0xe5, u16(1), u16(0), u16(0), u16(0), u16(3)), record(0x7d, u16(1), u16(1), u16(30 * 256), u16(0), u16(0), u16(0)), record(0x0208, u16(3), u16(0), u16(5), u16(800), u16(0), u16(0), u16(0x40), u16(0))];
    expect(await read({ records: [...records, ...view(0x06be)] })).toMatchObject({ merges: ["A1:D1"], frozen: { rows: 3, cols: 1 }, columnWidths: { B: 30 }, rowHeights: { 4: 40 } });
    // Uma tela só dividida usa o mesmo registro, com outro sentido.
    expect(await read({ records: [...records, ...view(0x06b6)] })).not.toHaveProperty("frozen");
  });

  it("avisa o que não trouxe", async () => {
    const chart = [record(0x0809, u16(0x0600), u16(0x20), new Uint8Array(12)), num(5, 5, 1), record(0x0a)];
    const file = buildXls([
      { name: "Vendas", records: [num(0, 0, 1), ...chart, ...chart, record(0x01be), record(0x01be), record(0x5d, u16(0x15), u16(18), u16(8))] },
      { name: "Gráfico", type: 2, records: [] },
      { name: "Escondida", hidden: true, records: [] },
    ]);
    const { spec, losses } = await readSpreadsheet(file);
    expect(spec.sheets.map((sheet) => [sheet.name, Object.keys(sheet.cells!)])).toEqual([["Vendas", ["A1"]], ["Escondida", []]]);
    expect(losses.map(({ code, count }) => [code, count])).toEqual([["chartBinary", 3], ["image", 1], ["hidden", 1], ["dataValidation", 1]]);
  });

  it.each<[string, () => Uint8Array, RegExp]>([
    ["com senha", () => buildXls([{ name: "A", records: [] }], [record(0x2f, u16(1)), xf()]), /senha/],
    ["xlsx com senha", () => buildCompound({ EncryptedPackage: new Uint8Array(10), EncryptionInfo: new Uint8Array(10) }), /senha/],
    ["Excel 95", () => buildCompound({ Book: new Uint8Array(10) }), /anterior à 97/],
    ["documento do Word", () => buildCompound({ WordDocument: new Uint8Array(10) }), /não é uma planilha/],
    ["cortado", () => buildXls([{ name: "A", records: [num(0, 0, 1)] }]).slice(0, 1200), /danificado/],
  ])("recusa %s", async (_name, make, message) => {
    await expect(readSpreadsheet(make())).rejects.toThrow(message);
  });
});
