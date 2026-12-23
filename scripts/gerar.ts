import { mkdir, readFile, writeFile } from "node:fs/promises";
import { basename, dirname, join } from "node:path";
import { compileWorkbook } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";

/** Gera um xlsx a partir de um arquivo JSON: `npm run gerar -- entrada.json [saida.xlsx]`. */
const [input = "exemplos/vendas.json", output = join("saida", `${basename(input, ".json")}.xlsx`)] = process.argv.slice(2);

const result = compileWorkbook(JSON.parse(await readFile(input, "utf8")));
if (result.ok) {
  await mkdir(dirname(output), { recursive: true });
  try {
    await writeFile(output, await writeXlsx(result.workbook));
    console.log(`Arquivo gerado: ${output}`);
  } catch (error) {
    // No Windows, um arquivo aberto no Excel fica bloqueado para gravação.
    if ((error as NodeJS.ErrnoException).code !== "EBUSY") throw error;
    console.error(`${output} está aberto em outro programa. Feche-o e tente de novo.`);
    process.exitCode = 1;
  }
} else {
  for (const problem of result.problems) console.error(`${problem.path}: ${problem.message} [${problem.code}]`);
  if (result.truncated) console.error("Há mais problemas além destes.");
  process.exitCode = 1;
}
