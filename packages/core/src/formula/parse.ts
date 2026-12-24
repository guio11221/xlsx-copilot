import { EXCEL } from "../excel/limits.ts";
import { walk, type BinaryOperator, type CellReference, type Expression } from "./ast.ts";
import { acceptsRange, ARRAY_FUNCTIONS, ELEMENTWISE_FUNCTIONS, infoOf, isFunctionName, PORTUGUESE_NAMES, portugueseName } from "./functions.ts";
import { FormulaSyntaxError, tokenize } from "./tokenize.ts";

/**
 * Operadores do que é resolvido por último ao que é resolvido primeiro.
 *
 * Segue o Excel, que difere da matemática e do JavaScript em dois pontos:
 * o sinal vem antes da potência (-2^2 = 4), e a potência é resolvida da
 * esquerda para a direita (2^3^2 = 64).
 */
const LEVELS: readonly (readonly BinaryOperator[])[] = [
  ["=", "<>", "<", "<=", ">", ">="],
  ["&"],
  ["+", "-"],
  ["*", "/"],
  ["^"],
];

export interface ParseOptions {
  /**
   * Como a fórmula cita valores: `column` usa `{chave}`, nas colunas de tabela;
   * `cell` usa endereços como `B2`, nas células livres.
   */
  references?: "column" | "cell";
}

/**
 * Interpreta uma fórmula como `{qtd} * {preco}`. O `=` inicial é opcional.
 *
 * @throws {FormulaSyntaxError} com uma mensagem pronta para o usuário.
 */
export function parseFormula(source: string, { references = "column" }: ParseOptions = {}): Expression {
  // Verificado antes de tudo para uma entrada enorme não gastar processamento.
  if (source.length > EXCEL.maxFormula) {
    throw new FormulaSyntaxError(`A fórmula pode ter até ${EXCEL.maxFormula} caracteres.`);
  }
  const tokens = tokenize(source.trim().replace(/^=/, ""));
  if (tokens.length === 0) throw new FormulaSyntaxError("A fórmula está vazia.");

  let position = 0;
  let depth = 0;

  const isSymbol = (symbol: string): boolean => {
    const token = tokens[position];
    return token?.type === "symbol" && token.symbol === symbol;
  };

  const expect = (symbol: string): void => {
    if (!isSymbol(symbol)) throw new FormulaSyntaxError(`Faltou "${symbol}" na fórmula.`);
    position++;
  };

  // O Excel limita o aninhamento, e sem um limite uma sequência longa de
  // parênteses estouraria a pilha do JavaScript.
  const nested = <T>(read: () => T): T => {
    if (++depth > EXCEL.maxFormulaNesting) {
      throw new FormulaSyntaxError(`A fórmula tem mais de ${EXCEL.maxFormulaNesting} níveis de aninhamento.`);
    }
    const result = read();
    depth--;
    return result;
  };

  const readLevel = (level: number): Expression => {
    const operators = LEVELS[level];
    if (!operators) return readUnary();
    let left = readLevel(level + 1);
    for (let operator = operators.find(isSymbol); operator; operator = operators.find(isSymbol)) {
      position++;
      left = { kind: "binary", operator, left, right: readLevel(level + 1) };
    }
    return left;
  };

  const readUnary = (): Expression => {
    for (const operator of ["-", "+"] as const) {
      if (isSymbol(operator)) {
        position++;
        return { kind: "unary", operator, operand: nested(readUnary) };
      }
    }
    return readPercent();
  };

  /** `10%` é calculado como `(10/100)`. A marca `percent` serve para escrevê-lo de volta. */
  const readPercent = (): Expression => {
    let value = readPrimary();
    while (isSymbol("%")) {
      position++;
      value = { kind: "group", percent: true, inner: { kind: "binary", operator: "/", left: value, right: { kind: "number", value: 100 } } };
    }
    return value;
  };

  const readPrimary = (): Expression => {
    const token = tokens[position++];
    if (!token) throw new FormulaSyntaxError("A fórmula está incompleta.");
    switch (token.type) {
      case "number":
        return { kind: "number", value: token.value };
      case "string":
        return { kind: "string", value: token.value };
      case "column":
        if (references === "cell") throw new FormulaSyntaxError(`{${token.key}} só funciona dentro de uma tabela. Use o endereço da célula.`);
        return { kind: "column", key: token.key };
      case "cell":
        if (references === "column") throw new FormulaSyntaxError("Em uma coluna de tabela, cite as colunas pelo nome, como {preco}.");
        return readCell(token.ref);
      case "sheet": {
        if (references === "column") throw new FormulaSyntaxError("Uma coluna de tabela só pode usar colunas da própria tabela. Faça esta conta fora dela.");
        const cell = tokens[position++];
        if (cell?.type !== "cell") throw new FormulaSyntaxError(`Faltou o endereço da célula depois de "${token.name}!".`);
        return { ...readCell(cell.ref), sheet: token.name };
      }
      case "refError":
        return { kind: "error", error: "#REF!" };
      case "name":
        return readName(token.name);
      case "symbol": {
        if (token.symbol !== "(") throw new FormulaSyntaxError(`"${token.symbol}" está fora de lugar na fórmula.`);
        const inner = nested(() => readLevel(0));
        expect(")");
        return { kind: "group", inner };
      }
    }
  };

  const readCell = (from: CellReference): Extract<Expression, { kind: "cell" | "range" }> => {
    if (!isSymbol(":")) return { kind: "cell", ref: from };
    position++;
    const end = tokens[position++];
    if (end?.type !== "cell") throw new FormulaSyntaxError("O intervalo está incompleto. Use algo como A1:B5.");
    const to = end.ref;
    // B5:A1 é o mesmo que A1:B5. Guardamos sempre do canto superior esquerdo.
    return {
      kind: "range",
      from: {
        row: Math.min(from.row, to.row),
        col: Math.min(from.col, to.col),
        fixedRow: from.row <= to.row ? from.fixedRow : to.fixedRow,
        fixedCol: from.col <= to.col ? from.fixedCol : to.fixedCol,
      },
      to: {
        row: Math.max(from.row, to.row),
        col: Math.max(from.col, to.col),
        fixedRow: from.row <= to.row ? to.fixedRow : from.fixedRow,
        fixedCol: from.col <= to.col ? to.fixedCol : from.fixedCol,
      },
    };
  };

  const readName = (written: string): Expression => {
    const name = written.toUpperCase();
    if (!isSymbol("(")) {
      if (name === "TRUE" || name === "FALSE") return { kind: "boolean", value: name === "TRUE" };
      throw new FormulaSyntaxError(
        references === "column" ? `"${written}" não é reconhecido. Para citar uma coluna, use {${written}}.` : `"${written}" não é reconhecido.`,
      );
    }
    if (!isFunctionName(name)) {
      const suggestion = PORTUGUESE_NAMES.get(name);
      throw new FormulaSyntaxError(
        suggestion
          ? `Use o nome em inglês: ${suggestion} em vez de ${name}. O Excel mostra o nome traduzido.`
          : `A função ${name} não é permitida ou não existe.`,
      );
    }
    position++;
    const args = nested(readArguments);
    const { min, max, pairs, onlyAddresses } = infoOf(name);
    if (args.length < min || args.length > max) {
      const amount = min === max ? `${min}` : `de ${min} a ${max}`;
      throw new FormulaSyntaxError(`${portugueseName(name)} recebe ${amount} argumento(s), mas foram informados ${args.length}.`);
    }
    if (pairs && (args.length - pairs.from) % 2 === 1) {
      throw new FormulaSyntaxError(`${portugueseName(name)} recebe argumentos em pares, e o último está sem o seu par.`);
    }
    if (onlyAddresses && !args.every((arg, index) => !acceptsRange(name, index) || isAddress(arg))) {
      throw new FormulaSyntaxError(`${portugueseName(name)} precisa de um intervalo de células, como A1:A10, onde foi informado um valor.`);
    }
    return { kind: "call", name, args };
  };

  const readArgument = (): Expression => (isSymbol(",") || isSymbol(")") ? { kind: "empty" } : readLevel(0));

  /** Lê até o `)`, que também é consumido. */
  const readArguments = (): Expression[] => {
    const args: Expression[] = [];
    if (!isSymbol(")")) {
      args.push(readArgument());
      while (isSymbol(",")) {
        position++;
        args.push(readArgument());
      }
    }
    expect(")");
    return args;
  };

  const expression = readLevel(0);
  if (position < tokens.length) throw new FormulaSyntaxError("Falta um operador entre dois valores da fórmula.");
  checkRanges(expression);
  return expression;
}

/** O que aponta para células: um endereço, um intervalo ou uma coluna da tabela. */
function isAddress(node: Expression): boolean {
  if (node.kind === "group") return isAddress(node.inner);
  return node.kind === "cell" || node.kind === "range" || node.kind === "column" || node.kind === "error";
}

/** Um intervalo só faz sentido nos argumentos que aceitam vários valores. */
function checkRanges(expression: Expression): void {
  const allowed = new Set<Expression>();
  /** Dentro de SUMPRODUCT, uma conta com intervalos é feita célula a célula. */
  const allowInside = (node: Expression): void => {
    allowed.add(node);
    if (node.kind === "group") allowInside(node.inner);
    if (node.kind === "unary") allowInside(node.operand);
    if (node.kind === "binary") [node.left, node.right].forEach(allowInside);
    if (node.kind === "call" && ELEMENTWISE_FUNCTIONS.has(node.name)) node.args.forEach(allowInside);
  };
  walk(expression, (node) => {
    if (node.kind === "call") {
      const allow = ARRAY_FUNCTIONS.has(node.name) ? allowInside : (arg: Expression) => allowed.add(arg);
      node.args.forEach((arg, index) => acceptsRange(node.name, index) && allow(arg));
    }
    if (node.kind === "range" && !allowed.has(node)) {
      throw new FormulaSyntaxError("Um intervalo, como A1:B5, só pode ser usado em funções como SOMA.");
    }
  });
}
