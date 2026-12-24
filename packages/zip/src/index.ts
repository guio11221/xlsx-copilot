/**
 * Grava e lê arquivos ZIP, o formato que embrulha as partes de um xlsx.
 *
 * O formato do arquivo é tratado aqui. A compressão em si (DEFLATE) é a que já
 * vem no Node e no Chromium, igual nos dois.
 */
export { createZip, type WrittenFile, type ZipSource } from "./create.ts";
export { openZip, ZipError, type ZipEntry } from "./open.ts";
