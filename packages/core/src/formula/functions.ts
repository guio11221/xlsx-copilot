import { EXCEL } from "../excel/limits.ts";

interface FunctionInfo {
  /** Nome no Excel em português. */
  portuguese: string;
  min: number;
  max: number;
  /** Argumentos que aceitam intervalos: todos ou só alguns, pela posição. */
  ranges?: "all" | readonly number[] | ((argument: number) => boolean);
  /** Nos argumentos de `ranges` só cabe um endereço. O Excel não abre um arquivo com SUMIF(5,...). */
  onlyAddresses?: true;
  /** Os argumentos a partir de `from` vêm em pares, como intervalo e critério. */
  pairs?: { from: number };
  /** Criada depois do formato xlsx. No arquivo, o nome leva o prefixo `_xlfn.`. */
  isNew?: true;
  /** Argumentos, como aparecem na ajuda da IDE. */
  usage: string;
  description: string;
}

const { maxFunctionArgs: MAX } = EXCEL;
/** Um intervalo para calcular, seguido de pares de intervalo e critério. */
const CONDITIONS = { min: 3, max: MAX, ranges: (argument: number) => argument === 0 || argument % 2 === 1, onlyAddresses: true, pairs: { from: 1 } } as const;
const MANY = { min: 1, max: MAX, ranges: "all" } as const;

/**
 * Funções permitidas. É uma lista fechada por dois motivos: só aceitamos o
 * que sabemos calcular na prévia, e funções como WEBSERVICE poderiam enviar
 * dados para fora quando o arquivo fosse aberto.
 *
 * Para incluir uma função: adicione aqui, em `evaluate.ts` e nos menus do
 * aplicativo (`function-groups.ts`).
 */
export const FUNCTIONS = {
  SUM: { portuguese: "SOMA", ...MANY, usage: "núm1; núm2; …", description: "Soma os números." },
  AVERAGE: { portuguese: "MÉDIA", ...MANY, usage: "núm1; núm2; …", description: "Média dos números." },
  COUNT: { portuguese: "CONT.NÚM", ...MANY, usage: "valor1; valor2; …", description: "Conta as células com números." },
  COUNTA: { portuguese: "CONT.VALORES", ...MANY, usage: "valor1; valor2; …", description: "Conta as células preenchidas." },
  MIN: { portuguese: "MÍNIMO", ...MANY, usage: "núm1; núm2; …", description: "O menor número." },
  MAX: { portuguese: "MÁXIMO", ...MANY, usage: "núm1; núm2; …", description: "O maior número." },
  MEDIAN: { portuguese: "MED", ...MANY, usage: "núm1; núm2; …", description: "O número do meio." },
  LARGE: { portuguese: "MAIOR", min: 2, max: 2, ranges: [0], usage: "intervalo; posição", description: "O maior número em uma posição, como o 2º maior." },
  SMALL: { portuguese: "MENOR", min: 2, max: 2, ranges: [0], usage: "intervalo; posição", description: "O menor número em uma posição, como o 2º menor." },
  RANK: { portuguese: "ORDEM", min: 2, max: 3, ranges: [1], onlyAddresses: true, usage: "número; intervalo; crescente", description: "Posição de um número na lista." },
  PRODUCT: { portuguese: "MULT", ...MANY, usage: "núm1; núm2; …", description: "Multiplica os números." },
  SUMPRODUCT: { portuguese: "SOMARPRODUTO", ...MANY, usage: "intervalo1; intervalo2; …", description: "Multiplica célula a célula e soma." },
  IF: { portuguese: "SE", min: 2, max: 3, usage: "teste; se_verdadeiro; se_falso", description: "Escolhe um valor conforme o teste." },
  IFERROR: { portuguese: "SEERRO", min: 2, max: 2, usage: "valor; se_erro", description: "Troca um erro por outro valor." },
  IFNA: { portuguese: "SENÃODISP", min: 2, max: 2, isNew: true, usage: "valor; se_não_encontrado", description: "Troca o erro #N/D por outro valor." },
  IFS: { portuguese: "SES", min: 2, max: MAX, pairs: { from: 0 }, isNew: true, usage: "teste1; valor1; teste2; valor2; …", description: "O valor do primeiro teste verdadeiro." },
  AND: { portuguese: "E", ...MANY, usage: "teste1; teste2; …", description: "Verdadeiro se todos forem verdadeiros." },
  OR: { portuguese: "OU", ...MANY, usage: "teste1; teste2; …", description: "Verdadeiro se algum for verdadeiro." },
  NOT: { portuguese: "NÃO", min: 1, max: 1, usage: "teste", description: "Inverte verdadeiro e falso." },
  SUMIF: { portuguese: "SOMASE", min: 2, max: 3, ranges: [0, 2], onlyAddresses: true, usage: "intervalo; critério; intervalo_soma", description: "Soma o que atende a um critério." },
  SUMIFS: { portuguese: "SOMASES", ...CONDITIONS, usage: "intervalo_soma; intervalo1; critério1; …", description: "Soma o que atende a vários critérios." },
  COUNTIF: { portuguese: "CONT.SE", min: 2, max: 2, ranges: [0], onlyAddresses: true, usage: "intervalo; critério", description: "Conta o que atende a um critério." },
  COUNTIFS: { portuguese: "CONT.SES", min: 2, max: MAX, ranges: (argument) => argument % 2 === 0, onlyAddresses: true, pairs: { from: 0 }, usage: "intervalo1; critério1; …", description: "Conta o que atende a vários critérios." },
  COUNTBLANK: { portuguese: "CONTAR.VAZIO", min: 1, max: 1, ranges: [0], onlyAddresses: true, usage: "intervalo", description: "Conta as células vazias." },
  AVERAGEIF: { portuguese: "MÉDIASE", min: 2, max: 3, ranges: [0, 2], onlyAddresses: true, usage: "intervalo; critério; intervalo_média", description: "Média do que atende a um critério." },
  AVERAGEIFS: { portuguese: "MÉDIASES", ...CONDITIONS, usage: "intervalo_média; intervalo1; critério1; …", description: "Média do que atende a vários critérios." },
  MAXIFS: { portuguese: "MÁXIMOSES", ...CONDITIONS, isNew: true, usage: "intervalo_máximo; intervalo1; critério1; …", description: "O maior número que atende aos critérios." },
  MINIFS: { portuguese: "MÍNIMOSES", ...CONDITIONS, isNew: true, usage: "intervalo_mínimo; intervalo1; critério1; …", description: "O menor número que atende aos critérios." },
  VLOOKUP: { portuguese: "PROCV", min: 3, max: 4, ranges: [1], usage: "valor; tabela; núm_coluna; aproximado", description: "Procura na primeira coluna e traz outra." },
  HLOOKUP: { portuguese: "PROCH", min: 3, max: 4, ranges: [1], usage: "valor; tabela; núm_linha; aproximado", description: "Procura na primeira linha e traz outra." },
  XLOOKUP: { portuguese: "PROCX", min: 3, max: 6, ranges: [1, 2], isNew: true, usage: "valor; onde_procurar; o_que_trazer; se_não_encontrado; tipo; direção", description: "Procura em um intervalo e traz o valor de outro." },
  INDEX: { portuguese: "ÍNDICE", min: 2, max: 3, ranges: [0], usage: "intervalo; núm_linha; núm_coluna", description: "A célula em uma posição do intervalo." },
  MATCH: { portuguese: "CORRESP", min: 2, max: 3, ranges: [1], usage: "valor; intervalo; tipo", description: "A posição de um valor no intervalo. Use tipo 0 para valor igual." },
  ROUND: { portuguese: "ARRED", min: 2, max: 2, usage: "número; casas", description: "Arredonda." },
  ROUNDUP: { portuguese: "ARREDONDAR.PARA.CIMA", min: 2, max: 2, usage: "número; casas", description: "Arredonda afastando do zero." },
  ROUNDDOWN: { portuguese: "ARREDONDAR.PARA.BAIXO", min: 2, max: 2, usage: "número; casas", description: "Arredonda em direção ao zero." },
  ABS: { portuguese: "ABS", min: 1, max: 1, usage: "número", description: "Valor sem o sinal." },
  INT: { portuguese: "INT", min: 1, max: 1, usage: "número", description: "Arredonda para baixo até um inteiro." },
  MOD: { portuguese: "MOD", min: 2, max: 2, usage: "número; divisor", description: "Resto da divisão." },
  POWER: { portuguese: "POTÊNCIA", min: 2, max: 2, usage: "número; expoente", description: "Eleva a uma potência." },
  SQRT: { portuguese: "RAIZ", min: 1, max: 1, usage: "número", description: "Raiz quadrada." },
  PMT: { portuguese: "PGTO", min: 3, max: 5, usage: "taxa; parcelas; valor; valor_final; no_início", description: "A parcela de um empréstimo." },
  TODAY: { portuguese: "HOJE", min: 0, max: 0, usage: "", description: "A data de hoje." },
  NOW: { portuguese: "AGORA", min: 0, max: 0, usage: "", description: "A data e a hora de agora." },
  DATE: { portuguese: "DATA", min: 3, max: 3, usage: "ano; mês; dia", description: "Monta uma data." },
  YEAR: { portuguese: "ANO", min: 1, max: 1, usage: "data", description: "O ano de uma data." },
  MONTH: { portuguese: "MÊS", min: 1, max: 1, usage: "data", description: "O mês de uma data, de 1 a 12." },
  DAY: { portuguese: "DIA", min: 1, max: 1, usage: "data", description: "O dia de uma data." },
  TIME: { portuguese: "TEMPO", min: 3, max: 3, usage: "hora; minuto; segundo", description: "Monta uma hora." },
  HOUR: { portuguese: "HORA", min: 1, max: 1, usage: "hora", description: "A hora, de 0 a 23." },
  MINUTE: { portuguese: "MINUTO", min: 1, max: 1, usage: "hora", description: "Os minutos, de 0 a 59." },
  SECOND: { portuguese: "SEGUNDO", min: 1, max: 1, usage: "hora", description: "Os segundos, de 0 a 59." },
  WEEKDAY: { portuguese: "DIA.DA.SEMANA", min: 1, max: 2, usage: "data; tipo", description: "O dia da semana. Com tipo 2, segunda é 1." },
  EDATE: { portuguese: "DATAM", min: 2, max: 2, usage: "data; meses", description: "A mesma data, meses depois." },
  EOMONTH: { portuguese: "FIMMÊS", min: 2, max: 2, usage: "data; meses", description: "O último dia do mês, meses depois." },
  DAYS: { portuguese: "DIAS", min: 2, max: 2, isNew: true, usage: "data_final; data_inicial", description: "Dias entre duas datas." },
  DATEDIF: { portuguese: "DATADIF", min: 3, max: 3, usage: "data_inicial; data_final; unidade", description: 'Tempo completo entre datas: "Y" em anos, "M" em meses, "D" em dias.' },
  NETWORKDAYS: { portuguese: "DIATRABALHOTOTAL", min: 2, max: 3, ranges: [2], usage: "data_inicial; data_final; feriados", description: "Dias úteis entre duas datas." },
  WORKDAY: { portuguese: "DIATRABALHO", min: 2, max: 3, ranges: [2], usage: "data_inicial; dias; feriados", description: "A data depois de tantos dias úteis." },
  CONCATENATE: { portuguese: "CONCATENAR", min: 1, max: MAX, usage: "texto1; texto2; …", description: "Junta textos." },
  CONCAT: { portuguese: "CONCAT", ...MANY, isNew: true, usage: "texto1; texto2; …", description: "Junta textos e intervalos." },
  TEXTJOIN: { portuguese: "UNIRTEXTO", min: 3, max: MAX, ranges: (argument) => argument >= 2, isNew: true, usage: "separador; ignorar_vazias; texto1; …", description: "Junta textos com um separador." },
  SUBSTITUTE: { portuguese: "SUBSTITUIR", min: 3, max: 4, usage: "texto; antigo; novo; ocorrência", description: "Troca um trecho do texto." },
  FIND: { portuguese: "PROCURAR", min: 2, max: 3, usage: "procurado; texto; início", description: "Posição de um trecho, diferenciando maiúsculas." },
  SEARCH: { portuguese: "LOCALIZAR", min: 2, max: 3, usage: "procurado; texto; início", description: "Posição de um trecho, sem diferenciar maiúsculas." },
  TEXT: { portuguese: "TEXTO", min: 2, max: 2, usage: "valor; formato", description: 'Escreve um número ou uma data com um formato, como "dd/mm/aaaa" ou "#.##0,00".' },
  LEN: { portuguese: "NÚM.CARACT", min: 1, max: 1, usage: "texto", description: "Quantidade de caracteres." },
  LEFT: { portuguese: "ESQUERDA", min: 1, max: 2, usage: "texto; quantidade", description: "Primeiros caracteres." },
  RIGHT: { portuguese: "DIREITA", min: 1, max: 2, usage: "texto; quantidade", description: "Últimos caracteres." },
  MID: { portuguese: "EXT.TEXTO", min: 3, max: 3, usage: "texto; início; quantidade", description: "Caracteres do meio." },
  UPPER: { portuguese: "MAIÚSCULA", min: 1, max: 1, usage: "texto", description: "Converte em maiúsculas." },
  LOWER: { portuguese: "MINÚSCULA", min: 1, max: 1, usage: "texto", description: "Converte em minúsculas." },
  TRIM: { portuguese: "ARRUMAR", min: 1, max: 1, usage: "texto", description: "Remove espaços sobrando." },
  PROPER: { portuguese: "PRI.MAIÚSCULA", min: 1, max: 1, usage: "texto", description: "Primeira letra de cada palavra em maiúscula." },
  REPT: { portuguese: "REPT", min: 2, max: 2, usage: "texto; vezes", description: "Repete um texto." },
  EXACT: { portuguese: "EXATO", min: 2, max: 2, usage: "texto1; texto2", description: "Compara textos diferenciando maiúsculas." },
  ISBLANK: { portuguese: "ÉCÉL.VAZIA", min: 1, max: 1, usage: "valor", description: "Verdadeiro se a célula estiver vazia." },
  ISNUMBER: { portuguese: "ÉNÚM", min: 1, max: 1, usage: "valor", description: "Verdadeiro se for um número." },
  ISTEXT: { portuguese: "ÉTEXTO", min: 1, max: 1, usage: "valor", description: "Verdadeiro se for um texto." },
  ISERROR: { portuguese: "ÉERROS", min: 1, max: 1, usage: "valor", description: "Verdadeiro se for um erro." },
  ISNA: { portuguese: "É.NÃO.DISP", min: 1, max: 1, usage: "valor", description: "Verdadeiro se for o erro #N/D." },
} as const satisfies Record<string, FunctionInfo>;

export type FunctionName = keyof typeof FUNCTIONS;

export function isFunctionName(name: string): name is FunctionName {
  return Object.hasOwn(FUNCTIONS, name);
}

export const infoOf = (name: FunctionName): FunctionInfo => FUNCTIONS[name];

export function acceptsRange(name: FunctionName, argument: number): boolean {
  const { ranges } = infoOf(name);
  if (typeof ranges === "function") return ranges(argument);
  return ranges === "all" || (ranges?.includes(argument) ?? false);
}

export function portugueseName(name: FunctionName): string {
  return FUNCTIONS[name].portuguese;
}

/** Do nome em português para o do arquivo, com e sem acento. */
export const PORTUGUESE_NAMES: ReadonlyMap<string, FunctionName> = new Map(
  (Object.keys(FUNCTIONS) as FunctionName[]).flatMap((name) => {
    const { portuguese } = FUNCTIONS[name];
    return [
      [portuguese, name],
      [portuguese.normalize("NFD").replace(/\p{M}/gu, ""), name],
    ] as const;
  }),
);
