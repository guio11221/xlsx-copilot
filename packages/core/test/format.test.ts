import { describe, expect, it } from "vitest";
import { changeDecimals, checkFormatCode, compileWorkbook, formatFromPortuguese, formatToPortuguese, formatValue, momentParts, momentToSerial, previewWorkbook, readPortugueseFormat, serialToMoment } from "../src/index.ts";

const show = (value: number | string, code: string) => formatValue(value, code).text;
/** 23/12/2026, uma quarta-feira, às 14:05:09. */
const MOMENT = 46_379 + (14 * 3600 + 5 * 60 + 9) / 86_400;

describe("números", () => {
  it.each<[string, number, string]>([
    ["0", 2.5, "3"],
    ["0.00", 1.005, "1,01"],
    ["0.00", 9.999, "10,00"],
    ["#,##0.00", 1234567.891, "1.234.567,89"],
    ["#,##0", 0, "0"],
    ["#,###", 0, ""],
    ["#.##", 5, "5,"],
    ["#.##", 0.25, ",25"],
    ["0.0##", 1.5, "1,5"],
    ["???.??", 1.5, "  1,5 "],
    ["00000-000", 1310100, "01310-100"],
    ['000"."000"."000-00', 12345678909, "123.456.789-09"],
    ["(00) 00000-0000", 11987654321, "(11) 98765-4321"],
    ["0000", -7, "-0007"],
    ["0,000", 7, "0.007"],
    ["0.0,", 12345, "12,3"],
    ['0.0,,"M"', 12_345_678, "12,3M"],
    ["0%", 0.125, "13%"],
    ["0.0%", 1.234, "123,4%"],
    ['0.0" kg"', 5, "5,0 kg"],
    ["General", 0.1 + 0.2, "0,3"],
    ['General" un"', 12, "12 un"],
    ["General", 1.5e11, "1,5E+11"],
    ["General", 2e-10, "2E-10"],
    ["General", 0.000012345678, "1,23457E-05"],
    ["General", 0.00005, "0,00005"],
    ["General", 1 / 3, "0,333333333"],
    ["General", 12345678909, "12345678909"],
    ["General", 46379.58690972222, "46379,58691"],
    ["General", 1234567.8912345, "1234567,891"],
    ["0", 1e15, "1000000000000000"],
    ["0.00E+00", 12345, "1,23E+04"],
    ["0.00E+00", 0.00012, "1,20E-04"],
    ["0.00E-00", 12345, "1,23E04"],
    ["0.0E+0", 9.99, "1,0E+1"],
    ["##0.0E+0", 12345, "12,3E+3"],
    ["##0.0E+0", 999_990, "1,0E+6"],
    ["0.00E+00", 0, "0,00E+00"],
    ["# ?/?", 1.25, "1 1/4"],
    ["# ?/?", 0.5, " 1/2"],
    ["# ?/?", 3, "3    "],
    ["# ??/??", 3.14159, "3 14/99"],
    ["# ?/8", 2.4, "2 3/8"],
    ["?/?", 1.5, "3/2"],
    ["# ?/?", 0.99, "1    "],
    ["# ???/???", 1 / 3, "   1/3  "],
  ])("%s de %d é %j", (code, value, expected) => expect(show(value, code)).toBe(expected));

  it.each<[string, number, string]>([
    ["#,##0;(#,##0)", -1234, "(1.234)"],
    ['0;-0;"zero"', 0, "zero"],
    ["0.0;;", -5, ""],
    [";;;", 5, ""],
    ['[>=1000]0.0,"k";0', 2500, "2,5k"],
    ['[>=1000]0.0,"k";0', 250, "250"],
    ['[>=1000]0.0,"k";0', -5, "-5"],
    ['[=1]0" dia";0" dias"', 1, "1 dia"],
    ['[=1]0" dia";0" dias"', 3, "3 dias"],
    ["[<=99999999]0000-0000;(00) 00000-0000", 11987654321, "(11) 98765-4321"],
    ["[>100]0.0", 1.25, "1,25"],
    ['[<-999]0.0,"K";0', -2500, "-2,5K"],
    ["_(* #,##0_);_(* (#,##0);_(* -_);_(@_)", -5, " (5)"],
  ])("escolhe a parte certa: %s de %d", (code, value, expected) => {
    expect(show(value, code)).toBe(expected);
  });

  it("informa a cor e o lugar do preenchimento", () => {
    expect(formatValue(-5, "0;[Red]-0")).toEqual({ text: "-5", color: "#FF0000" });
    expect(formatValue(5, "[Color10]0")).toEqual({ text: "5", color: "#008000" });
    expect(formatValue(5, '"R$"* 0.00')).toEqual({ text: "R$5,00", fill: { at: 2, char: " " } });
    expect(formatValue(-5, '"R$"*-0')).toEqual({ text: "-R$5", fill: { at: 3, char: "-" } });
  });

  it("escreve os textos com a última parte", () => {
    expect(show("Ana", '0;-0;0;"Sr. "@')).toBe("Sr. Ana");
    expect(show("Ana", '0;@" *"')).toBe("Ana *");
    expect(show("Ana", ";;;")).toBe("");
    expect(show("Ana", "0.00")).toBe("Ana");
    expect(show(1.5, "@")).toBe("1,5");
  });
});

describe("datas e horas", () => {
  it.each<[string, number, string]>([
    ["dd/mm/yyyy hh:mm:ss", MOMENT, "23/12/2026 14:05:09"],
    ["d-mmm-yy", MOMENT, "23-dez-26"],
    ["dddd, d \"de\" mmmm \"de\" yyyy", MOMENT, "quarta-feira, 23 de dezembro de 2026"],
    ["ddd mmmmm", MOMENT, "qua d"],
    ["[$-409]dddd, mmmm d", MOMENT, "Wednesday, December 23"],
    ["[$-F800]dddd, mmmm dd, yyyy", MOMENT, "quarta-feira, 23 de dezembro de 2026"],
    ["[$-F400]h:mm:ss AM/PM", MOMENT, "14:05:09"],
    ["h:mm AM/PM", MOMENT, "2:05 PM"],
    ["h:mm a/p", 0, "12:00 a"],
    ["h:mm", 23.9999 / 24, "23:59"],
    ["h:mm", 12.5 / 24, "12:30"],
    ["hh:mm:ss", 0.999999, "00:00:00"],
    ["mm:ss.0", 90.26 / 86_400, "01:30,3"],
    ["ss.000", 1.234 / 86_400, "01,234"],
    ["[h]:mm", 1.5, "36:00"],
    ["[hh]:mm:ss", 0.05, "01:12:00"],
    ["[mm]:ss", 0.0625, "90:00"],
    ["[s]", 0.001, "86"],
    ["m/d/yyyy h:m", MOMENT, "12/23/2026 14:5"],
    ["dd.mm.yy", 46_379, "23.12.26"],
    ["dd/mm/yyyy", 60, "29/02/1900"],
    ["dd/mm/yyyy", 0, "00/01/1900"],
    ["ddd", 1, "dom"],
    ["dd/mm/yyyy", -1, "########"],
    ["dd/mm/yyyy", 1e9, "########"],
  ])("%s de %d é %s", (code, value, expected) => expect(show(value, code)).toBe(expected));

  it("vai de texto a número e volta", () => {
    for (const [text, serial] of [["12:00", 0.5], ["36:00", 1.5], ["2026-12-23", 46_379], ["2026-12-23T18:00", 46_379.75], ["00:00:01.5", 1.5 / 86_400]] as const) expect(momentToSerial(text)).toBe(serial);
    for (const wrong of ["", "12", "12:60", "T12:00", "2026-02-30T10:00", "2026-12-23T24:00", "2026-12-23 "]) expect(momentToSerial(wrong)).toBeNull();
    expect(serialToMoment(MOMENT)).toEqual({ date: "2026-12-23", time: "14:05:09" });
    expect(serialToMoment(0.5)).toEqual({ date: null, time: "12:00" });
    expect(serialToMoment(-1)).toBeNull();
    for (let minute = 0; minute < 1440; minute++) {
      const time = `${String(Math.floor(minute / 60)).padStart(2, "0")}:${String(minute % 60).padStart(2, "0")}`;
      expect(show(momentToSerial(time)!, "hh:mm")).toBe(time);
      expect(serialToMoment(46_379 + momentToSerial(time)!)!.time).toBe(time);
    }
  });

  it("sabe o que o formato mostra", () => {
    const parts = (code: string) => momentParts({ type: "custom", code });
    expect(parts("hh:mm")).toEqual({ date: false, time: true, elapsed: false });
    expect(parts("dd/mm hh:mm")).toEqual({ date: true, time: true, elapsed: false });
    expect(parts("mm:ss")).toEqual({ date: false, time: true, elapsed: false });
    expect(parts("mmm")).toEqual({ date: true, time: false, elapsed: false });
    expect(parts("[h]:mm")).toEqual({ date: false, time: true, elapsed: true });
    expect(parts('0" h"')).toBeNull();
  });
});

describe("código", () => {
  it.each(["", '0"kg', "0 kg", "0;0;0;0;0", "0.0.0", "[Rosa]0", "[h", "@ 0", "@;0", "0;0;0;0", "hh:mm 0", "0.00E+", "0E+0.0", "0\\", "ss.0000", "General 0"])("recusa %j", (code) => {
    expect(checkFormatCode(code)).toEqual(expect.any(String));
  });

  it("muda as casas decimais em todas as partes", () => {
    expect(changeDecimals("#,##0;[Red]-#,##0", 1)).toBe("#,##0.0;[Red]-#,##0.0");
    expect(changeDecimals('0.0" kg"', -1)).toBe('0" kg"');
    expect(changeDecimals("0.00E+00", -1)).toBe("0.0E+00");
    expect(changeDecimals("0%", 1)).toBe("0.0%");
    expect(changeDecimals("0", -1)).toBeNull();
    expect(changeDecimals("hh:mm", 1)).toBeNull();
    expect(changeDecimals(".0", -1)).toBeNull();
    expect(changeDecimals("%E+0", 1)).toBeNull();
  });

  it.each([
    ["#,##0.00", "#.##0,00"],
    ["dd/mm/yyyy hh:mm", "dd/mm/aaaa hh:mm"],
    ["mm:ss.0", "mm:ss,0"],
    ["dd.mm.yyyy", "dd.mm.aaaa"],
    ['[Red][<0.5]0.0"a.b";General;@', '[Vermelho][<0,5]0,0"a.b";Geral;@'],
    ["[Color10]0", "[Cor 10]0"],
    ["h:mm AM/PM", "h:mm AM/PM"],
    ["@", "@"],
    ["yyyyAM/PM", "aaaaAM/PM"],
    ['_-"R$"* #,##0.00_-', '_-"R$"* #.##0,00_-'],
  ])("%s em português é %s", (code, portuguese) => {
    expect(formatToPortuguese(code)).toBe(portuguese);
    expect(formatFromPortuguese(portuguese)).toBe(code.replace("Color10", "Color10"));
  });

  it("explica o erro com o código em português", () => {
    expect(readPortugueseFormat("dd/mm/aaaa")).toEqual({ code: "dd/mm/yyyy" });
    expect(readPortugueseFormat(" ")).toEqual({ error: "Escreva o código do formato, como 0,00 ou hh:mm." });
    expect(readPortugueseFormat("0 kg")).toEqual({ error: 'Escreva os textos entre aspas: "kg".' });
  });
});

describe("no documento", () => {
  const HOUR = { type: "custom", code: "hh:mm" } as const;
  it("aceita horas por extenso em células e tabelas", () => {
    const result = compileWorkbook({
      version: 1,
      sheets: [{
        name: "Ponto",
        blocks: [{ id: "t", type: "table", at: "A1", columns: [{ key: "a", header: "Entrada", ...HOUR }, { key: "b", header: "Total", type: "formula", formula: "{a}*24", format: { type: "custom", code: '0.0" h"' } }], rows: [{ a: "08:30" }, { a: 0.5 }] }],
        cells: { D1: { value: "14:30", format: HOUR }, D2: { value: "folga", format: HOUR }, D3: { formula: "HOUR(D1)*60+MINUTE(D1)" }, D4: { formula: "TIME(25,30,0)", format: HOUR }, D5: { formula: "SECOND(0.5+1/86400)" } },
      }],
    });
    if (!result.ok) throw new Error(JSON.stringify(result.problems));
    const at = (row: number, col: number) => result.workbook.sheets[0]!.cells.find((cell) => cell.row === row && cell.col === col)!;
    expect(at(2, 1)).toMatchObject({ value: 8.5 / 24, numberFormat: "hh:mm" });
    expect(at(2, 2)).toMatchObject({ value: 8.5, numberFormat: '0.0" h"' });
    expect([1, 2, 3, 4, 5].map((row) => at(row, 4).value)).toEqual([14.5 / 24, "folga", 870, 1.5 / 24, 1]);
  });

  it("soma horas além de 24, e não soma datas", () => {
    const total = (code: string, fn: "sum" | "max") => {
      const { problems, sheets } = previewWorkbook({
        version: 1,
        sheets: [{ name: "A", blocks: [{ id: "t", type: "table", at: "A1", columns: [{ key: "a", header: "a", type: "custom", code }], rows: [{ a: "18:00" }, { a: "20:00" }] }, { id: "r", type: "summary", below: "t", column: "a", fn }] }],
      });
      return problems[0]?.code ?? show(sheets[0]!.cells.at(-1)!.value as number, sheets[0]!.cells.at(-1)!.numberFormat!);
    };
    expect(total("hh:mm", "sum")).toBe("38:00");
    expect(total("hh:mm:ss", "sum")).toBe("38:00:00");
    expect(total("hh:mm", "max")).toBe("20:00");
    expect(total("dd/mm hh:mm", "sum")).toBe("SUMMARY_TYPE_MISMATCH");
    expect(total("dd/mm hh:mm", "max")).toBe("00/01 20:00");
  });

  it("aponta códigos e horas errados sem quebrar a prévia", () => {
    const { problems, sheets } = previewWorkbook({
      version: 1,
      sheets: [{
        name: "A",
        blocks: [{ id: "t", type: "table", at: "A1", columns: [{ key: "a", header: "a", ...HOUR }, { key: "b", header: "b", type: "custom", code: "0 kg" }], rows: [{ a: "25h" }] }],
        cells: { D1: { value: 5, format: { type: "custom", code: "[" } } },
      }],
    });
    expect(problems.map(({ code, path }) => [code, path]).sort()).toEqual([
      ["FORMAT_INVALID", "sheets[0].blocks[0].columns[1].code"],
      ["FORMAT_INVALID", "sheets[0].cells.D1.format.code"],
      ["VALUE_DATE_INVALID", "sheets[0].blocks[0].rows[0].a"],
    ]);
    expect(sheets[0]!.cells.find(({ col }) => col === 4)!.numberFormat).toBeUndefined();
  });
});

it("aceita R$ sem aspas, como o Excel", () => {
  expect(readPortugueseFormat("R$ #.##0,00")).toEqual({ code: '"R$" #,##0.00' });
});
