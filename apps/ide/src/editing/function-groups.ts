import type { FunctionName } from "@xlsx-copilot/core";

/** Menus da guia Fórmulas, com as funções mais usadas primeiro. */
export const FUNCTION_GROUPS: Record<string, readonly FunctionName[]> = {
  "Lógica": ["IF", "IFS", "IFERROR", "IFNA", "AND", "OR", "NOT"],
  "Matemática": ["SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "PRODUCT", "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "ABS", "MOD", "POWER", "SQRT", "PMT"],
  "Estatística": ["AVERAGE", "AVERAGEIF", "AVERAGEIFS", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "MIN", "MINIFS", "MAX", "MAXIFS", "MEDIAN", "LARGE", "SMALL", "RANK"],
  "Pesquisa": ["XLOOKUP", "VLOOKUP", "HLOOKUP", "INDEX", "MATCH"],
  "Data e hora": ["TODAY", "NOW", "DATE", "TIME", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY", "EDATE", "EOMONTH", "DAYS", "DATEDIF", "NETWORKDAYS", "WORKDAY"],
  "Texto": ["TEXT", "CONCATENATE", "CONCAT", "TEXTJOIN", "LEFT", "RIGHT", "MID", "LEN", "FIND", "SEARCH", "SUBSTITUTE", "UPPER", "LOWER", "PROPER", "TRIM", "REPT", "EXACT"],
  "Informação": ["ISBLANK", "ISNUMBER", "ISTEXT", "ISERROR", "ISNA"],
};
