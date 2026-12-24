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
  MODE: { portuguese: "MODO", ...MANY, usage: "núm1; núm2; …", description: "O número que mais se repete." },
  "MODE.SNGL": { portuguese: "MODO.ÚNICO", ...MANY, isNew: true, usage: "núm1; núm2; …", description: "O mesmo que MODO." },
  STDEV: { portuguese: "DESVPAD", ...MANY, usage: "núm1; núm2; …", description: "Desvio padrão de uma amostra." },
  "STDEV.S": { portuguese: "DESVPAD.A", ...MANY, isNew: true, usage: "núm1; núm2; …", description: "O mesmo que DESVPAD." },
  STDEVP: { portuguese: "DESVPADP", ...MANY, usage: "núm1; núm2; …", description: "Desvio padrão da população inteira." },
  "STDEV.P": { portuguese: "DESVPAD.P", ...MANY, isNew: true, usage: "núm1; núm2; …", description: "O mesmo que DESVPADP." },
  VAR: { portuguese: "VAR", ...MANY, usage: "núm1; núm2; …", description: "Variância de uma amostra." },
  "VAR.S": { portuguese: "VAR.A", ...MANY, isNew: true, usage: "núm1; núm2; …", description: "O mesmo que VAR." },
  VARP: { portuguese: "VARP", ...MANY, usage: "núm1; núm2; …", description: "Variância da população inteira." },
  "VAR.P": { portuguese: "VAR.P", ...MANY, isNew: true, usage: "núm1; núm2; …", description: "O mesmo que VARP." },
  PERCENTILE: { portuguese: "PERCENTIL", min: 2, max: 2, ranges: [0], usage: "intervalo; k", description: "O valor abaixo do qual fica uma parte dos números, como 0,9 para 90%." },
  "PERCENTILE.INC": { portuguese: "PERCENTIL.INC", min: 2, max: 2, ranges: [0], isNew: true, usage: "intervalo; k", description: "O mesmo que PERCENTIL." },
  QUARTILE: { portuguese: "QUARTIL", min: 2, max: 2, ranges: [0], usage: "intervalo; quarto", description: "O valor que separa um quarto dos números, de 0 a 4." },
  "QUARTILE.INC": { portuguese: "QUARTIL.INC", min: 2, max: 2, ranges: [0], isNew: true, usage: "intervalo; quarto", description: "O mesmo que QUARTIL." },
  GEOMEAN: { portuguese: "MÉDIA.GEOMÉTRICA", ...MANY, usage: "núm1; núm2; …", description: "Média geométrica, usada em taxas de crescimento." },
  CORREL: { portuguese: "CORREL", min: 2, max: 2, ranges: "all", usage: "intervalo1; intervalo2", description: "Quanto duas listas variam juntas, de -1 a 1." },
  SLOPE: { portuguese: "INCLINAÇÃO", min: 2, max: 2, ranges: "all", usage: "valores_y; valores_x", description: "Quanto y muda a cada unidade de x, na reta mais próxima." },
  INTERCEPT: { portuguese: "INTERCEPÇÃO", min: 2, max: 2, ranges: "all", usage: "valores_y; valores_x", description: "O valor de y quando x é zero, na reta mais próxima." },
  FORECAST: { portuguese: "PREVISÃO", min: 3, max: 3, ranges: [1, 2], usage: "x; valores_y; valores_x", description: "Estima y para um novo x, pela reta mais próxima." },
  RANK: { portuguese: "ORDEM", min: 2, max: 3, ranges: [1], onlyAddresses: true, usage: "número; intervalo; crescente", description: "Posição de um número na lista." },
  "RANK.EQ": { portuguese: "ORDEM.EQ", min: 2, max: 3, ranges: [1], onlyAddresses: true, isNew: true, usage: "número; intervalo; crescente", description: "O mesmo que ORDEM." },
  PRODUCT: { portuguese: "MULT", ...MANY, usage: "núm1; núm2; …", description: "Multiplica os números." },
  SUMPRODUCT: { portuguese: "SOMARPRODUTO", ...MANY, usage: "intervalo1; intervalo2; …", description: "Multiplica célula a célula e soma. Aceita testes, como (A1:A9=\"Sul\")*B1:B9." },
  SUBTOTAL: { portuguese: "SUBTOTAL", min: 2, max: MAX, ranges: (argument) => argument >= 1, onlyAddresses: true, usage: "cálculo; intervalo1; …", description: "Soma (9), média (1) ou outro cálculo só das linhas que o filtro mostra." },
  SUMSQ: { portuguese: "SOMAQUAD", ...MANY, usage: "núm1; núm2; …", description: "Soma os quadrados dos números." },
  IF: { portuguese: "SE", min: 2, max: 3, usage: "teste; se_verdadeiro; se_falso", description: "Escolhe um valor conforme o teste." },
  IFERROR: { portuguese: "SEERRO", min: 2, max: 2, usage: "valor; se_erro", description: "Troca um erro por outro valor." },
  IFNA: { portuguese: "SENÃODISP", min: 2, max: 2, isNew: true, usage: "valor; se_não_encontrado", description: "Troca o erro #N/D por outro valor." },
  IFS: { portuguese: "SES", min: 2, max: MAX, pairs: { from: 0 }, isNew: true, usage: "teste1; valor1; teste2; valor2; …", description: "O valor do primeiro teste verdadeiro." },
  AND: { portuguese: "E", ...MANY, usage: "teste1; teste2; …", description: "Verdadeiro se todos forem verdadeiros." },
  OR: { portuguese: "OU", ...MANY, usage: "teste1; teste2; …", description: "Verdadeiro se algum for verdadeiro." },
  NOT: { portuguese: "NÃO", min: 1, max: 1, usage: "teste", description: "Inverte verdadeiro e falso." },
  XOR: { portuguese: "XOR", ...MANY, isNew: true, usage: "teste1; teste2; …", description: "Verdadeiro se a quantidade de verdadeiros for ímpar." },
  SWITCH: { portuguese: "PARÂMETRO", min: 3, max: MAX, isNew: true, usage: "valor; caso1; resultado1; …; senão", description: "Troca um valor pelo resultado do caso igual a ele." },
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
  XMATCH: { portuguese: "CORRESPX", min: 2, max: 4, ranges: [1], isNew: true, usage: "valor; intervalo; tipo; direção", description: "A posição de um valor igual no intervalo." },
  LOOKUP: { portuguese: "PROC", min: 2, max: 3, ranges: [1, 2], usage: "valor; onde_procurar; o_que_trazer", description: "Procura em uma lista em ordem crescente." },
  CHOOSE: { portuguese: "ESCOLHER", min: 2, max: MAX, usage: "posição; valor1; valor2; …", description: "O valor de uma posição da lista." },
  ROW: { portuguese: "LIN", min: 0, max: 1, ranges: [0], onlyAddresses: true, usage: "célula", description: "O número da linha. Sem argumento, a da própria fórmula." },
  COLUMN: { portuguese: "COL", min: 0, max: 1, ranges: [0], onlyAddresses: true, usage: "célula", description: "O número da coluna. Sem argumento, a da própria fórmula." },
  ROWS: { portuguese: "LINS", min: 1, max: 1, ranges: [0], onlyAddresses: true, usage: "intervalo", description: "Quantas linhas há no intervalo." },
  COLUMNS: { portuguese: "COLS", min: 1, max: 1, ranges: [0], onlyAddresses: true, usage: "intervalo", description: "Quantas colunas há no intervalo." },
  ROUND: { portuguese: "ARRED", min: 2, max: 2, usage: "número; casas", description: "Arredonda." },
  ROUNDUP: { portuguese: "ARREDONDAR.PARA.CIMA", min: 2, max: 2, usage: "número; casas", description: "Arredonda afastando do zero." },
  ROUNDDOWN: { portuguese: "ARREDONDAR.PARA.BAIXO", min: 2, max: 2, usage: "número; casas", description: "Arredonda em direção ao zero." },
  TRUNC: { portuguese: "TRUNCAR", min: 1, max: 2, usage: "número; casas", description: "Corta as casas decimais, sem arredondar." },
  CEILING: { portuguese: "TETO", min: 2, max: 2, usage: "número; múltiplo", description: "Arredonda para cima até um múltiplo, como de 0,05 em 0,05." },
  FLOOR: { portuguese: "ARREDMULTB", min: 2, max: 2, usage: "número; múltiplo", description: "Arredonda para baixo até um múltiplo." },
  MROUND: { portuguese: "MARRED", min: 2, max: 2, usage: "número; múltiplo", description: "Arredonda até o múltiplo mais próximo." },
  EVEN: { portuguese: "PAR", min: 1, max: 1, usage: "número", description: "Arredonda até o próximo número par." },
  ODD: { portuguese: "ÍMPAR", min: 1, max: 1, usage: "número", description: "Arredonda até o próximo número ímpar." },
  ABS: { portuguese: "ABS", min: 1, max: 1, usage: "número", description: "Valor sem o sinal." },
  INT: { portuguese: "INT", min: 1, max: 1, usage: "número", description: "Arredonda para baixo até um inteiro." },
  MOD: { portuguese: "MOD", min: 2, max: 2, usage: "número; divisor", description: "Resto da divisão." },
  QUOTIENT: { portuguese: "QUOCIENTE", min: 2, max: 2, usage: "número; divisor", description: "A parte inteira da divisão." },
  POWER: { portuguese: "POTÊNCIA", min: 2, max: 2, usage: "número; expoente", description: "Eleva a uma potência." },
  SQRT: { portuguese: "RAIZ", min: 1, max: 1, usage: "número", description: "Raiz quadrada." },
  SIGN: { portuguese: "SINAL", min: 1, max: 1, usage: "número", description: "1 para positivo, -1 para negativo e 0 para zero." },
  EXP: { portuguese: "EXP", min: 1, max: 1, usage: "número", description: "O número e elevado a uma potência." },
  LN: { portuguese: "LN", min: 1, max: 1, usage: "número", description: "Logaritmo natural." },
  LOG: { portuguese: "LOG", min: 1, max: 2, usage: "número; base", description: "Logaritmo em uma base. Sem ela, vale 10." },
  LOG10: { portuguese: "LOG10", min: 1, max: 1, usage: "número", description: "Logaritmo de base 10." },
  FACT: { portuguese: "FATORIAL", min: 1, max: 1, usage: "número", description: "O fatorial de um número." },
  COMBIN: { portuguese: "COMBIN", min: 2, max: 2, usage: "total; escolhidos", description: "De quantas formas dá para escolher itens de um grupo." },
  GCD: { portuguese: "MDC", ...MANY, usage: "núm1; núm2; …", description: "Máximo divisor comum." },
  LCM: { portuguese: "MMC", ...MANY, usage: "núm1; núm2; …", description: "Mínimo múltiplo comum." },
  PI: { portuguese: "PI", min: 0, max: 0, usage: "", description: "O número pi." },
  SIN: { portuguese: "SEN", min: 1, max: 1, usage: "ângulo", description: "Seno de um ângulo em radianos." },
  COS: { portuguese: "COS", min: 1, max: 1, usage: "ângulo", description: "Cosseno de um ângulo em radianos." },
  TAN: { portuguese: "TAN", min: 1, max: 1, usage: "ângulo", description: "Tangente de um ângulo em radianos." },
  ASIN: { portuguese: "ASEN", min: 1, max: 1, usage: "número", description: "O ângulo que tem esse seno, em radianos." },
  ACOS: { portuguese: "ACOS", min: 1, max: 1, usage: "número", description: "O ângulo que tem esse cosseno, em radianos." },
  ATAN: { portuguese: "ATAN", min: 1, max: 1, usage: "número", description: "O ângulo que tem essa tangente, em radianos." },
  ATAN2: { portuguese: "ATAN2", min: 2, max: 2, usage: "x; y", description: "O ângulo até um ponto, em radianos." },
  RADIANS: { portuguese: "RADIANOS", min: 1, max: 1, usage: "ângulo", description: "Converte graus em radianos." },
  DEGREES: { portuguese: "GRAUS", min: 1, max: 1, usage: "ângulo", description: "Converte radianos em graus." },
  RAND: { portuguese: "ALEATÓRIO", min: 0, max: 0, usage: "", description: "Um número qualquer entre 0 e 1. Muda a cada cálculo." },
  RANDBETWEEN: { portuguese: "ALEATÓRIOENTRE", min: 2, max: 2, usage: "menor; maior", description: "Um número inteiro qualquer entre dois. Muda a cada cálculo." },
  PMT: { portuguese: "PGTO", min: 3, max: 5, usage: "taxa; parcelas; valor; valor_final; no_início", description: "A parcela de um empréstimo." },
  IPMT: { portuguese: "IPGTO", min: 4, max: 6, usage: "taxa; parcela; parcelas; valor; valor_final; no_início", description: "Os juros dentro de uma parcela." },
  PPMT: { portuguese: "PPGTO", min: 4, max: 6, usage: "taxa; parcela; parcelas; valor; valor_final; no_início", description: "Quanto uma parcela abate da dívida." },
  PV: { portuguese: "VP", min: 3, max: 5, usage: "taxa; parcelas; pagamento; valor_final; no_início", description: "Quanto valem hoje os pagamentos futuros." },
  FV: { portuguese: "VF", min: 3, max: 5, usage: "taxa; parcelas; pagamento; valor; no_início", description: "Quanto um investimento vai valer no fim." },
  NPER: { portuguese: "NPER", min: 3, max: 5, usage: "taxa; pagamento; valor; valor_final; no_início", description: "Quantas parcelas são necessárias." },
  RATE: { portuguese: "TAXA", min: 3, max: 6, usage: "parcelas; pagamento; valor; valor_final; no_início; estimativa", description: "Os juros por período de um empréstimo." },
  NPV: { portuguese: "VPL", min: 2, max: MAX, ranges: (argument) => argument >= 1, usage: "taxa; valor1; valor2; …", description: "Valor presente de uma série de entradas e saídas." },
  IRR: { portuguese: "TIR", min: 1, max: 2, ranges: [0], usage: "valores; estimativa", description: "A taxa de retorno de um investimento." },
  SLN: { portuguese: "DPD", min: 3, max: 3, usage: "custo; valor_residual; vida_útil", description: "Depreciação igual em todos os períodos." },
  EFFECT: { portuguese: "EFETIVA", min: 2, max: 2, usage: "taxa_nominal; períodos", description: "A taxa anual com os juros sobre juros." },
  NOMINAL: { portuguese: "NOMINAL", min: 2, max: 2, usage: "taxa_efetiva; períodos", description: "A taxa anual sem os juros sobre juros." },
  TODAY: { portuguese: "HOJE", min: 0, max: 0, usage: "", description: "A data de hoje." },
  NOW: { portuguese: "AGORA", min: 0, max: 0, usage: "", description: "A data e a hora de agora." },
  DATE: { portuguese: "DATA", min: 3, max: 3, usage: "ano; mês; dia", description: "Monta uma data." },
  DATEVALUE: { portuguese: "DATA.VALOR", min: 1, max: 1, usage: "texto", description: "Converte um texto, como \"23/12/2026\", em data." },
  YEAR: { portuguese: "ANO", min: 1, max: 1, usage: "data", description: "O ano de uma data." },
  MONTH: { portuguese: "MÊS", min: 1, max: 1, usage: "data", description: "O mês de uma data, de 1 a 12." },
  DAY: { portuguese: "DIA", min: 1, max: 1, usage: "data", description: "O dia de uma data." },
  TIME: { portuguese: "TEMPO", min: 3, max: 3, usage: "hora; minuto; segundo", description: "Monta uma hora." },
  HOUR: { portuguese: "HORA", min: 1, max: 1, usage: "hora", description: "A hora, de 0 a 23." },
  MINUTE: { portuguese: "MINUTO", min: 1, max: 1, usage: "hora", description: "Os minutos, de 0 a 59." },
  SECOND: { portuguese: "SEGUNDO", min: 1, max: 1, usage: "hora", description: "Os segundos, de 0 a 59." },
  WEEKDAY: { portuguese: "DIA.DA.SEMANA", min: 1, max: 2, usage: "data; tipo", description: "O dia da semana. Com tipo 2, segunda é 1." },
  WEEKNUM: { portuguese: "NÚMSEMANA", min: 1, max: 2, usage: "data; tipo", description: "O número da semana no ano. Com tipo 2, ela começa na segunda." },
  ISOWEEKNUM: { portuguese: "NÚMSEMANAISO", min: 1, max: 1, isNew: true, usage: "data", description: "O número da semana no padrão internacional." },
  EDATE: { portuguese: "DATAM", min: 2, max: 2, usage: "data; meses", description: "A mesma data, meses depois." },
  EOMONTH: { portuguese: "FIMMÊS", min: 2, max: 2, usage: "data; meses", description: "O último dia do mês, meses depois." },
  DAYS: { portuguese: "DIAS", min: 2, max: 2, isNew: true, usage: "data_final; data_inicial", description: "Dias entre duas datas." },
  DATEDIF: { portuguese: "DATADIF", min: 3, max: 3, usage: "data_inicial; data_final; unidade", description: 'Tempo completo entre datas: "Y" em anos, "M" em meses, "D" em dias.' },
  YEARFRAC: { portuguese: "FRAÇÃOANO", min: 2, max: 3, usage: "data_inicial; data_final; base", description: "O tempo entre duas datas, em anos." },
  NETWORKDAYS: { portuguese: "DIATRABALHOTOTAL", min: 2, max: 3, ranges: [2], usage: "data_inicial; data_final; feriados", description: "Dias úteis entre duas datas." },
  WORKDAY: { portuguese: "DIATRABALHO", min: 2, max: 3, ranges: [2], usage: "data_inicial; dias; feriados", description: "A data depois de tantos dias úteis." },
  CONCATENATE: { portuguese: "CONCATENAR", min: 1, max: MAX, usage: "texto1; texto2; …", description: "Junta textos." },
  CONCAT: { portuguese: "CONCAT", ...MANY, isNew: true, usage: "texto1; texto2; …", description: "Junta textos e intervalos." },
  TEXTJOIN: { portuguese: "UNIRTEXTO", min: 3, max: MAX, ranges: (argument) => argument >= 2, isNew: true, usage: "separador; ignorar_vazias; texto1; …", description: "Junta textos com um separador." },
  SUBSTITUTE: { portuguese: "SUBSTITUIR", min: 3, max: 4, usage: "texto; antigo; novo; ocorrência", description: "Troca um trecho do texto." },
  FIND: { portuguese: "PROCURAR", min: 2, max: 3, usage: "procurado; texto; início", description: "Posição de um trecho, diferenciando maiúsculas." },
  SEARCH: { portuguese: "LOCALIZAR", min: 2, max: 3, usage: "procurado; texto; início", description: "Posição de um trecho, sem diferenciar maiúsculas." },
  TEXT: { portuguese: "TEXTO", min: 2, max: 2, usage: "valor; formato", description: 'Escreve um número ou uma data com um formato, como "dd/mm/aaaa" ou "#.##0,00".' },
  VALUE: { portuguese: "VALOR", min: 1, max: 1, usage: "texto", description: 'Converte um texto, como "1.234,50", em número.' },
  REPLACE: { portuguese: "MUDAR", min: 4, max: 4, usage: "texto; início; quantidade; novo", description: "Troca os caracteres de uma posição." },
  CLEAN: { portuguese: "TIRAR", min: 1, max: 1, usage: "texto", description: "Remove quebras de linha e caracteres invisíveis." },
  CHAR: { portuguese: "CARACT", min: 1, max: 1, usage: "número", description: "O caractere de um código. 10 é a quebra de linha." },
  CODE: { portuguese: "CÓDIGO", min: 1, max: 1, usage: "texto", description: "O código do primeiro caractere." },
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
  ISNONTEXT: { portuguese: "É.NÃO.TEXTO", min: 1, max: 1, usage: "valor", description: "Verdadeiro se não for um texto." },
  ISLOGICAL: { portuguese: "ÉLÓGICO", min: 1, max: 1, usage: "valor", description: "Verdadeiro se for verdadeiro ou falso." },
  ISEVEN: { portuguese: "ÉPAR", min: 1, max: 1, usage: "número", description: "Verdadeiro se for par." },
  ISODD: { portuguese: "ÉIMPAR", min: 1, max: 1, usage: "número", description: "Verdadeiro se for ímpar." },
  ISERROR: { portuguese: "ÉERROS", min: 1, max: 1, usage: "valor", description: "Verdadeiro se for um erro." },
  ISERR: { portuguese: "ÉERRO", min: 1, max: 1, usage: "valor", description: "Verdadeiro se for um erro diferente de #N/D." },
  ISNA: { portuguese: "É.NÃO.DISP", min: 1, max: 1, usage: "valor", description: "Verdadeiro se for o erro #N/D." },
  NA: { portuguese: "NÃO.DISP", min: 0, max: 0, usage: "", description: "O erro #N/D, que os gráficos pulam." },
} as const satisfies Record<string, FunctionInfo>;

export type FunctionName = keyof typeof FUNCTIONS;

/** As que calculam um intervalo inteiro de uma vez, como em `SUMPRODUCT((A1:A9="x")*B1:B9)`. */
export const ARRAY_FUNCTIONS: ReadonlySet<FunctionName> = new Set(["SUMPRODUCT", "LOOKUP"]);

/**
 * As que, dentro das de cima, aceitam um intervalo no lugar de um valor e são
 * calculadas célula a célula. As outras, como IF, o Excel só calcula assim em
 * uma fórmula de matriz, e por isso ficam de fora: o resultado seria outro.
 */
export const ELEMENTWISE_FUNCTIONS: ReadonlySet<FunctionName> = new Set([
  "ABS", "INT", "MOD", "ROUND", "ROUNDUP", "ROUNDDOWN", "TRUNC", "SIGN", "SQRT", "POWER", "EXP", "LN", "LOG10",
  "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY", "DATE",
  "LEN", "LEFT", "RIGHT", "MID", "UPPER", "LOWER", "TRIM", "PROPER", "EXACT", "FIND", "SEARCH", "SUBSTITUTE", "TEXT", "VALUE",
  "NOT", "ISBLANK", "ISNUMBER", "ISTEXT", "ISNONTEXT", "ISLOGICAL", "ISERROR", "ISERR", "ISNA",
  "ROW", "COLUMN", "COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS",
]);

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
