import type { WorkbookSpec } from "@xlsx-copilot/core";

/** Documento novo: uma aba em branco, como em qualquer planilha. */
export const INITIAL_DOCUMENT: WorkbookSpec = { version: 1, sheets: [{ name: "Planilha1", blocks: [] }] };
