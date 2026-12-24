import type { FunctionName } from "@xlsx-copilot/core";

/** Menus da guia Fórmulas, com as funções mais usadas primeiro. */
export const FUNCTION_GROUPS: Record<string, readonly FunctionName[]> = {
  "Lógica": ["IF", "IFS", "SWITCH", "IFERROR", "IFNA", "AND", "OR", "NOT", "XOR"],
  "Matemática": [
    "SUM", "SUMIF", "SUMIFS", "SUBTOTAL", "SUMPRODUCT", "PRODUCT", "ROUND", "ROUNDUP", "ROUNDDOWN", "TRUNC", "INT", "CEILING", "FLOOR", "MROUND", "EVEN", "ODD",
    "ABS", "SIGN", "MOD", "QUOTIENT", "POWER", "SQRT", "EXP", "LN", "LOG", "LOG10", "SUMSQ", "FACT", "COMBIN", "GCD", "LCM", "RAND", "RANDBETWEEN",
    "PI", "SIN", "COS", "TAN", "ASIN", "ACOS", "ATAN", "ATAN2", "RADIANS", "DEGREES",
  ],
  "Estatística": [
    "AVERAGE", "AVERAGEIF", "AVERAGEIFS", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "MIN", "MINIFS", "MAX", "MAXIFS", "MEDIAN", "MODE", "MODE.SNGL",
    "LARGE", "SMALL", "RANK", "RANK.EQ", "STDEV", "STDEV.S", "STDEVP", "STDEV.P", "VAR", "VAR.S", "VARP", "VAR.P", "PERCENTILE", "PERCENTILE.INC",
    "QUARTILE", "QUARTILE.INC", "GEOMEAN", "CORREL", "SLOPE", "INTERCEPT", "FORECAST",
  ],
  "Financeira": ["PMT", "IPMT", "PPMT", "PV", "FV", "NPER", "RATE", "NPV", "IRR", "EFFECT", "NOMINAL", "SLN"],
  "Pesquisa": ["XLOOKUP", "VLOOKUP", "HLOOKUP", "LOOKUP", "INDEX", "MATCH", "XMATCH", "CHOOSE", "ROW", "COLUMN", "ROWS", "COLUMNS"],
  "Data e hora": [
    "TODAY", "NOW", "DATE", "TIME", "DATEVALUE", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY", "WEEKNUM", "ISOWEEKNUM", "EDATE", "EOMONTH", "DAYS",
    "DATEDIF", "YEARFRAC", "NETWORKDAYS", "WORKDAY",
  ],
  "Texto": [
    "TEXT", "VALUE", "CONCATENATE", "CONCAT", "TEXTJOIN", "LEFT", "RIGHT", "MID", "LEN", "FIND", "SEARCH", "SUBSTITUTE", "REPLACE", "UPPER", "LOWER", "PROPER", "TRIM", "CLEAN",
    "REPT", "EXACT", "CHAR", "CODE",
  ],
  "Informação": ["ISBLANK", "ISNUMBER", "ISTEXT", "ISNONTEXT", "ISLOGICAL", "ISEVEN", "ISODD", "ISERROR", "ISERR", "ISNA", "NA"],
};
