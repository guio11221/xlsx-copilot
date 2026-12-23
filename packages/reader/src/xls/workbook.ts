import type { LossList } from "../losses.ts";
import type { RawWorkbook } from "../raw.ts";
import { damaged, ReadError } from "../read-error.ts";
import type { CompoundFile } from "./compound.ts";
import { readGlobals } from "./globals.ts";
import { readXlsSheet } from "./worksheet.ts";

/** Lê a planilha de um .xls, do Excel 97 ao 2003. */
export function readXls(file: CompoundFile, losses: LossList): RawWorkbook {
  const content = file.file("Workbook");
  if (!content) {
    if (file.file("EncryptedPackage")) throw new ReadError("O arquivo está protegido por senha. No Excel, salve uma cópia sem senha.");
    if (file.file("Book")) throw new ReadError("O arquivo é de uma versão do Excel anterior à 97. Abra-o no Excel e salve uma cópia como .xlsx.");
    throw new ReadError("O arquivo não é uma planilha do Excel.");
  }
  const { sheets, formulas, hasPivot, ...shared } = readGlobals(content);
  if (hasPivot) losses.add("pivot");
  if (file.hasFolder("_VBA_PROJECT_CUR")) losses.add("macro");
  if (sheets.length === 0) throw damaged();

  const found: RawWorkbook["sheets"] = [];
  for (const { name, position, kind, isHidden } of sheets) {
    if (kind === "chart") losses.add("chartBinary");
    if (kind !== "cells") continue;
    if (isHidden) losses.add("hidden");
    found.push({ name, read: () => readXlsSheet(content, position, formulas) });
  }
  return { ...shared, sheets: found };
}
