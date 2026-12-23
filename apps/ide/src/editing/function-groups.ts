import type { FunctionName } from "@xlsx-copilot/core";

/** Menus da guia Fórmulas, com as funções mais usadas primeiro. */
export const FUNCTION_GROUPS: Record<string, readonly FunctionName[]> = {
  "Lógica": ["IF", "IFS", "IFERROR", "IFNA", "AND", "OR", "NOT"],
  "Matemática": ["SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "PRODUCT", "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "ABS", "MOD", "POWER", "SQRT", "PMT"],
  "Estatística": ["AVERAGE", "AVERAGEIF", "AVERAGEIFS", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "MIN", "MINIFS", "MAX", "MAXIFS", "MEDIAN", "LARGE", "SMALL", "RANK"],
  "Pesquisa": ["XLOOKUP", "VLOOKUP", "HLOOKUP", "INDEX", "MATCH"],
  "Data": ["TODAY", "DATE", "YEAR", "MONTH", "DAY", "WEEKDAY", "EDATE", "EOMONTH", "DAYS", "DATEDIF", "NETWORKDAYS", "WORKDAY"],
  "Texto": ["CONCATENATE", "CONCAT", "TEXTJOIN", "LEFT", "RIGHT", "MID", "LEN", "FIND", "SEARCH", "SUBSTITUTE", "UPPER", "LOWER", "PROPER", "TRIM", "REPT", "EXACT"],
  "Informação": ["ISBLANK", "ISNUMBER", "ISTEXT", "ISERROR", "ISNA"],
};
