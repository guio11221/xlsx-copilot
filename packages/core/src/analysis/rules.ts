import type { ConditionalFormat, PathSegment, SheetSpec, Validation } from "@xlsx-copilot/spec";
import { formatAddress, formatRange, parseAddress, parseRange, type Area } from "../excel/address.ts";
import { EXCEL } from "../excel/limits.ts";
import { hasInvalidCharacter } from "../excel/text.ts";
import type { Expression } from "../formula/ast.ts";
import { parseFormula } from "../formula/parse.ts";
import { referencedRanges } from "../formula/references.ts";
import { FormulaSyntaxError } from "../formula/tokenize.ts";
import type { ProblemList } from "../problem-list.ts";
import type { SheetFinder } from "./cells.ts";
import { overlaps } from "./layout.ts";

/** O que cabe em uma lista escrita na própria regra, contando as vírgulas entre as opções. */
export const MAX_LIST_TEXT = 255;

/** Uma regra entendida, seja de formatação condicional ou de validação. */
export interface AnalyzedRule<Rule> {
  rule: Rule;
  area: Area;
  /** As fórmulas da regra, na ordem em que o arquivo as grava. */
  formulas: Expression[];
}

/** Lê o intervalo de uma regra, que também pode ser uma célula só. `null` se não estiver na forma `A1` ou `A1:B3`. */
export function parseRuleRange(range: string): Area | null {
  const cell = parseAddress(range);
  const area = cell ? { top: cell.row, bottom: cell.row, left: cell.col, right: cell.col } : parseRange(range);
  return area && formatRuleRange(area) === range ? area : null;
}

export function formatRuleRange(area: Area): string {
  return area.top === area.bottom && area.left === area.right ? formatAddress({ row: area.top, col: area.left }) : formatRange(area);
}

/** Confere as regras de formatação condicional. As que tiverem problema ficam de fora do resultado. */
export function analyzeConditionalFormats(sheet: SheetSpec, sheetPath: readonly PathSegment[], findSheet: SheetFinder, problems: ProblemList): AnalyzedRule<ConditionalFormat>[] {
  return (sheet.conditionalFormats ?? []).flatMap((rule, index) => {
    const reader = new RuleReader([...sheetPath, "conditionalFormats", index], findSheet, problems);
    const area = reader.range(rule.range);
    const formulas = rule.type === "compare" ? reader.limits(rule) : rule.type === "formula" ? [reader.formula("formula", rule.formula)] : [];
    if (rule.type === "text") reader.text("text", rule.text);
    return reader.finish(rule, area, formulas);
  });
}

/** Confere as validações. Além das regras em si, duas não podem valer para a mesma célula. */
export function analyzeValidations(sheet: SheetSpec, sheetPath: readonly PathSegment[], findSheet: SheetFinder, problems: ProblemList): AnalyzedRule<Validation>[] {
  const accepted: AnalyzedRule<Validation>[] = [];
  (sheet.validations ?? []).forEach((rule, index) => {
    const path = [...sheetPath, "validations", index];
    const reader = new RuleReader(path, findSheet, problems);
    const area = reader.range(rule.range);
    for (const part of ["prompt", "error"] as const) {
      reader.text(`${part}.title`, rule[part]?.title ?? "");
      reader.text(`${part}.text`, rule[part]?.text ?? "");
    }
    const formulas = rule.type === "list" ? reader.list(rule) : rule.type === "formula" ? [reader.formula("formula", rule.formula)] : reader.limits(rule);
    for (const found of reader.finish(rule, area, formulas)) {
      const other = accepted.find((candidate) => overlaps(candidate.area, found.area));
      if (other) problems.add("RULE_OVERLAP", path, `As validações de ${rule.range} e de ${other.rule.range} valem para as mesmas células.`);
      else accepted.push(found);
    }
  });
  return accepted;
}

/** Lê as partes de uma regra, lembrando se alguma teve problema. */
class RuleReader {
  readonly #path: readonly PathSegment[];
  readonly #findSheet: SheetFinder;
  readonly #problems: ProblemList;
  #isValid = true;

  constructor(path: readonly PathSegment[], findSheet: SheetFinder, problems: ProblemList) {
    this.#path = path;
    this.#findSheet = findSheet;
    this.#problems = problems;
  }

  finish<Rule>(rule: Rule, area: Area | null, formulas: (Expression | null)[]): AnalyzedRule<Rule>[] {
    return this.#isValid && area ? [{ rule, area, formulas: formulas.filter((formula) => formula !== null) }] : [];
  }

  range(text: string): Area | null {
    const area = parseRuleRange(text);
    if (!area) this.#fail("RULE_INVALID", "range", `"${text}" não é um intervalo, como B2:B50, nem uma célula, como B2.`);
    return area;
  }

  text(field: string, text: string): void {
    if (hasInvalidCharacter(text)) this.#fail("TEXT_INVALID", field, "O texto contém um caractere de controle que o Excel não aceita.");
  }

  /** Um limite ou, em "entre", os dois. */
  limits({ operator, value, other }: { operator: string; value: string; other?: string | undefined }): (Expression | null)[] {
    const needsBoth = operator === "between" || operator === "notBetween";
    if (needsBoth !== (other !== undefined)) this.#fail("RULE_INVALID", "other", needsBoth ? "Informe também o segundo limite." : "Esta comparação usa um valor só.");
    return [this.formula("value", value), ...(other === undefined ? [] : [this.formula("other", other)])];
  }

  list({ values, source }: { values?: string[] | undefined; source?: string | undefined }): (Expression | null)[] {
    if ((values === undefined) === (source === undefined)) {
      this.#fail("RULE_INVALID", "", "Uma lista usa as opções de `values` ou o intervalo de `source`, e um dos dois é obrigatório.");
      return [];
    }
    if (source !== undefined) return [this.#source(source)];
    if (values!.join(",").length > MAX_LIST_TEXT) this.#fail("RULE_INVALID", "values", `As opções somam mais de ${MAX_LIST_TEXT} caracteres. Escreva-as em células e use o intervalo delas.`);
    values!.forEach((value, index) => {
      this.text(`values[${index}]`, value);
      // O arquivo separa as opções com vírgulas e tira os espaços das pontas.
      if (value === "" || value.includes(",") || value.trim() !== value) this.#fail("RULE_INVALID", `values[${index}]`, "Uma opção não pode ser vazia, ter vírgula nem começar ou terminar com espaço. Escreva as opções em células e use o intervalo delas.");
    });
    return [{ kind: "string", value: values!.join(",") }];
  }

  formula(field: string, source: string): Expression | null {
    return this.#parse(field, source, source);
  }

  /** Um intervalo solto não é uma fórmula, então ele é lido como o argumento de uma função. */
  #source(source: string): Expression | null {
    const call = this.#parse("source", source, `ROWS(${source})`);
    const range = call?.kind === "call" ? call.args[0]! : null;
    if (range?.kind === "cell" || (range?.kind === "range" && (range.from.col === range.to.col || range.from.row === range.to.row))) return range;
    if (call) this.#fail("RULE_INVALID", "source", "As opções precisam estar em uma só coluna ou em uma só linha, como Listas!$A$2:$A$20.");
    return null;
  }

  #parse(field: string, source: string, parsed: string): Expression | null {
    try {
      if (source.length > EXCEL.maxFormula) throw new FormulaSyntaxError(`A fórmula passa de ${EXCEL.maxFormula} caracteres.`);
      const expression = parseFormula(parsed, { references: "cell" });
      const unknown = referencedRanges(expression).find(({ sheet }) => sheet !== undefined && this.#findSheet(sheet) === undefined);
      if (unknown) this.#fail("FORMULA_UNKNOWN_SHEET", field, `Não existe uma aba chamada "${unknown.sheet}".`);
      return expression;
    } catch (error) {
      if (!(error instanceof FormulaSyntaxError)) throw error;
      this.#fail("FORMULA_SYNTAX", field, error.message);
      return null;
    }
  }

  #fail(code: Parameters<ProblemList["add"]>[0], field: string, message: string): void {
    this.#isValid = false;
    const path = field.split(".").flatMap((part): PathSegment[] => {
      const [, name = part, index] = /^(\w*)\[(\d+)\]$/.exec(part) ?? [];
      return [...(name === "" ? [] : [name]), ...(index === undefined ? [] : [Number(index)])];
    });
    this.#problems.add(code, [...this.#path, ...path], message);
  }
}
