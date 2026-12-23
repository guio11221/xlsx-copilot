import { dateToSerial, momentParts, momentToSerial, renameInFormula, serialToDate, type Column, type ColumnType, type NumericFormat, type RowValue, type TableBlock } from "@xlsx-copilot/core";
import { parseInput, toEditText } from "./input.ts";
import { keyFromHeader } from "./keys.ts";
import type { BlockRef } from "./commands.ts";

export type TableCommand =
  | ({ type: "setCell"; row: number; column: number; value: RowValue } & BlockRef)
  | ({ type: "addColumn"; column: number } & BlockRef)
  | ({ type: "removeColumn"; column: number } & BlockRef)
  | ({ type: "moveColumn"; column: number; to: number } & BlockRef)
  | ({ type: "setHeader"; column: number; header: string } & BlockRef)
  | ({ type: "renameKey"; column: number; key: string } & BlockRef)
  | ({ type: "setColumnType"; column: number; columnType: ColumnType } & BlockRef)
  | ({ type: "setFormat"; column: number; format: NumericFormat | null } & BlockRef)
  | ({ type: "setFormula"; column: number; formula: string } & BlockRef);

/** Aplica uma mudança a uma tabela. O que está fora dela é por conta de quem chama. */
export function editTable(table: TableBlock, command: TableCommand): TableBlock {
  const { columns, rows } = table;
  switch (command.type) {
    case "setCell":
      return setCell(table, command.row, columns[command.column]!.key, command.value);
    case "addColumn": {
      const header = `Coluna ${columns.length + 1}`;
      const column: Column = { key: keyFromHeader(header, columns.map(({ key }) => key)), header, type: "text" };
      return { ...table, columns: columns.toSpliced(command.column, 0, column) };
    }
    case "removeColumn": {
      // O formato exige ao menos uma coluna por tabela.
      if (columns.length === 1) return table;
      const { key } = columns[command.column]!;
      return { ...table, columns: columns.toSpliced(command.column, 1), rows: rows.map((row) => omit(row, key)) };
    }
    case "moveColumn": {
      const column = columns[command.column]!;
      return { ...table, columns: columns.toSpliced(command.column, 1).toSpliced(command.to, 0, column) };
    }
    case "setHeader": {
      const column = columns[command.column]!;
      const others = columns.toSpliced(command.column, 1).map(({ key }) => key);
      const renamed = { ...table, columns: columns.with(command.column, { ...column, header: command.header }) };
      // A chave acompanha o título até o usuário escolher outra.
      const automatic = column.key === keyFromHeader(column.header, others);
      return automatic ? renameKey(renamed, command.column, keyFromHeader(command.header, others)) : renamed;
    }
    case "renameKey":
      return renameKey(table, command.column, command.key);
    case "setColumnType":
      return changeType(table, command.column, command.columnType);
    case "setFormat": {
      const column = columns[command.column]!;
      if (column.type === "formula") {
        const { format: _previous, ...rest } = column;
        return replaceColumn(table, command.column, command.format ? { ...rest, format: command.format } : rest);
      }
      if (command.format?.type !== column.type) throw new Error("O formato não corresponde ao tipo da coluna.");
      return replaceColumn(table, command.column, { ...baseOf(column), ...command.format });
    }
    case "setFormula": {
      const column = columns[command.column]!;
      if (column.type !== "formula") throw new Error("A coluna não é de fórmula.");
      return replaceColumn(table, command.column, { ...column, formula: command.formula });
    }
  }
}

/** Grava um valor, criando linhas se faltarem. `null` apaga. */
function setCell(table: TableBlock, index: number, key: string, value: RowValue): TableBlock {
  const current = table.rows[index];
  if (value === null && !current) return table;
  const rows = [...table.rows];
  while (rows.length < index) rows.push({});
  rows[index] = value === null ? omit(current!, key) : { ...current, [key]: value };
  return { ...table, rows };
}

function renameKey(table: TableBlock, index: number, key: string): TableBlock {
  const previous = table.columns[index]!.key;
  if (previous === key) return table;
  return {
    ...table,
    columns: table.columns.map((column, position) => {
      const renamed = position === index ? { ...column, key } : column;
      return renamed.type === "formula" ? { ...renamed, formula: renameInFormula(renamed.formula, previous, key) } : renamed;
    }),
    rows: table.rows.map((row) => (Object.hasOwn(row, previous) ? { ...omit(row, previous), [key]: row[previous]! } : row)),
  };
}

function changeType(table: TableBlock, index: number, type: ColumnType): TableBlock {
  const column = table.columns[index]!;
  if (column.type === type) return table;
  const next = replaceColumn(table, index, createColumn(type, baseOf(column)));
  const { key } = column;
  return {
    ...next,
    rows: table.rows.map((row) => {
      if (!Object.hasOwn(row, key)) return row;
      // Uma coluna calculada não guarda valores. O desfazer os traz de volta.
      if (type === "formula") return omit(row, key);
      // Refaz a leitura do texto: "10,5" em coluna de texto vira o número 10.5.
      return { ...row, [key]: convertValue(row[key]!, column, next.columns[index]!) };
    }),
  };
}

function convertValue(value: RowValue, from: Column, to: Column): RowValue {
  if (from.type === "custom" || to.type === "custom") {
    // Entre números, datas e horas muda só a forma de mostrar.
    const serial = typeof value === "string" ? (from.type === "date" ? dateToSerial(value) : from.type === "custom" && momentParts(from) ? momentToSerial(value) : null) : value;
    if (typeof serial === "number") {
      if (["number", "currency", "percent", "custom"].includes(to.type)) return serial;
      if (to.type === "date" && Number.isInteger(serial)) return serialToDate(serial) ?? value;
    }
  }
  return parseInput(toEditText(value, from), to);
}

function createColumn(type: ColumnType, base: ReturnType<typeof baseOf>): Column {
  switch (type) {
    case "currency":
      return { ...base, type, currency: "BRL" };
    case "formula":
      return { ...base, type, formula: "" };
    case "custom":
      return { ...base, type, code: "General" };
    default:
      return { ...base, type };
  }
}

/** Os campos que toda coluna tem, sem os do tipo atual. */
function baseOf({ key, header, width, style }: Column) {
  return { key, header, ...(width !== undefined && { width }), ...(style && { style }) };
}

function replaceColumn(table: TableBlock, index: number, column: Column): TableBlock {
  return { ...table, columns: table.columns.with(index, column) };
}

function omit<T>(record: Record<string, T>, key: string): Record<string, T> {
  const { [key]: _removed, ...rest } = record;
  return rest;
}
