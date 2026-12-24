# Funções

No aplicativo, use o nome em português e separe os argumentos com ponto e vírgula. Na API
e nos projetos salvos, os nomes são em inglês, com vírgula: `SUMIF(A1:A9,"Sul",B1:B9)`.

Uma função fora desta lista é recusada. Ao abrir ou converter um arquivo que a use, a
célula fica com o último resultado gravado, e o relatório diz qual função faltou.

## Lógica

| Função | Em inglês | O que faz |
|---|---|---|
| `SE(teste; se_verdadeiro; se_falso)` | `IF` | Escolhe um valor conforme o teste. |
| `SES(teste1; valor1; teste2; valor2; …)` | `IFS` | O valor do primeiro teste verdadeiro. |
| `PARÂMETRO(valor; caso1; resultado1; …; senão)` | `SWITCH` | Troca um valor pelo resultado do caso igual a ele. |
| `SEERRO(valor; se_erro)` | `IFERROR` | Troca um erro por outro valor. |
| `SENÃODISP(valor; se_não_encontrado)` | `IFNA` | Troca o erro #N/D por outro valor. |
| `E(teste1; teste2; …)` | `AND` | Verdadeiro se todos forem verdadeiros. |
| `OU(teste1; teste2; …)` | `OR` | Verdadeiro se algum for verdadeiro. |
| `NÃO(teste)` | `NOT` | Inverte verdadeiro e falso. |
| `XOR(teste1; teste2; …)` | `XOR` | Verdadeiro se a quantidade de verdadeiros for ímpar. |

## Matemática

| Função | Em inglês | O que faz |
|---|---|---|
| `SOMA(núm1; núm2; …)` | `SUM` | Soma os números. |
| `SOMASE(intervalo; critério; intervalo_soma)` | `SUMIF` | Soma o que atende a um critério. |
| `SOMASES(intervalo_soma; intervalo1; critério1; …)` | `SUMIFS` | Soma o que atende a vários critérios. |
| `SUBTOTAL(cálculo; intervalo1; …)` | `SUBTOTAL` | Soma (9), média (1) ou outro cálculo só das linhas que o filtro mostra. |
| `SOMARPRODUTO(intervalo1; intervalo2; …)` | `SUMPRODUCT` | Multiplica célula a célula e soma. Aceita testes, como (A1:A9="Sul")*B1:B9. |
| `MULT(núm1; núm2; …)` | `PRODUCT` | Multiplica os números. |
| `ARRED(número; casas)` | `ROUND` | Arredonda. |
| `ARREDONDAR.PARA.CIMA(número; casas)` | `ROUNDUP` | Arredonda afastando do zero. |
| `ARREDONDAR.PARA.BAIXO(número; casas)` | `ROUNDDOWN` | Arredonda em direção ao zero. |
| `TRUNCAR(número; casas)` | `TRUNC` | Corta as casas decimais, sem arredondar. |
| `INT(número)` | `INT` | Arredonda para baixo até um inteiro. |
| `TETO(número; múltiplo)` | `CEILING` | Arredonda para cima até um múltiplo, como de 0,05 em 0,05. |
| `ARREDMULTB(número; múltiplo)` | `FLOOR` | Arredonda para baixo até um múltiplo. |
| `MARRED(número; múltiplo)` | `MROUND` | Arredonda até o múltiplo mais próximo. |
| `PAR(número)` | `EVEN` | Arredonda até o próximo número par. |
| `ÍMPAR(número)` | `ODD` | Arredonda até o próximo número ímpar. |
| `ABS(número)` | `ABS` | Valor sem o sinal. |
| `SINAL(número)` | `SIGN` | 1 para positivo, -1 para negativo e 0 para zero. |
| `MOD(número; divisor)` | `MOD` | Resto da divisão. |
| `QUOCIENTE(número; divisor)` | `QUOTIENT` | A parte inteira da divisão. |
| `POTÊNCIA(número; expoente)` | `POWER` | Eleva a uma potência. |
| `RAIZ(número)` | `SQRT` | Raiz quadrada. |
| `EXP(número)` | `EXP` | O número e elevado a uma potência. |
| `LN(número)` | `LN` | Logaritmo natural. |
| `LOG(número; base)` | `LOG` | Logaritmo em uma base. Sem ela, vale 10. |
| `LOG10(número)` | `LOG10` | Logaritmo de base 10. |
| `SOMAQUAD(núm1; núm2; …)` | `SUMSQ` | Soma os quadrados dos números. |
| `FATORIAL(número)` | `FACT` | O fatorial de um número. |
| `COMBIN(total; escolhidos)` | `COMBIN` | De quantas formas dá para escolher itens de um grupo. |
| `MDC(núm1; núm2; …)` | `GCD` | Máximo divisor comum. |
| `MMC(núm1; núm2; …)` | `LCM` | Mínimo múltiplo comum. |
| `ALEATÓRIO()` | `RAND` | Um número qualquer entre 0 e 1. Muda a cada cálculo. |
| `ALEATÓRIOENTRE(menor; maior)` | `RANDBETWEEN` | Um número inteiro qualquer entre dois. Muda a cada cálculo. |
| `PI()` | `PI` | O número pi. |
| `SEN(ângulo)` | `SIN` | Seno de um ângulo em radianos. |
| `COS(ângulo)` | `COS` | Cosseno de um ângulo em radianos. |
| `TAN(ângulo)` | `TAN` | Tangente de um ângulo em radianos. |
| `ASEN(número)` | `ASIN` | O ângulo que tem esse seno, em radianos. |
| `ACOS(número)` | `ACOS` | O ângulo que tem esse cosseno, em radianos. |
| `ATAN(número)` | `ATAN` | O ângulo que tem essa tangente, em radianos. |
| `ATAN2(x; y)` | `ATAN2` | O ângulo até um ponto, em radianos. |
| `RADIANOS(ângulo)` | `RADIANS` | Converte graus em radianos. |
| `GRAUS(ângulo)` | `DEGREES` | Converte radianos em graus. |

## Estatística

| Função | Em inglês | O que faz |
|---|---|---|
| `MÉDIA(núm1; núm2; …)` | `AVERAGE` | Média dos números. |
| `MÉDIASE(intervalo; critério; intervalo_média)` | `AVERAGEIF` | Média do que atende a um critério. |
| `MÉDIASES(intervalo_média; intervalo1; critério1; …)` | `AVERAGEIFS` | Média do que atende a vários critérios. |
| `CONT.NÚM(valor1; valor2; …)` | `COUNT` | Conta as células com números. |
| `CONT.VALORES(valor1; valor2; …)` | `COUNTA` | Conta as células preenchidas. |
| `CONTAR.VAZIO(intervalo)` | `COUNTBLANK` | Conta as células vazias. |
| `CONT.SE(intervalo; critério)` | `COUNTIF` | Conta o que atende a um critério. |
| `CONT.SES(intervalo1; critério1; …)` | `COUNTIFS` | Conta o que atende a vários critérios. |
| `MÍNIMO(núm1; núm2; …)` | `MIN` | O menor número. |
| `MÍNIMOSES(intervalo_mínimo; intervalo1; critério1; …)` | `MINIFS` | O menor número que atende aos critérios. |
| `MÁXIMO(núm1; núm2; …)` | `MAX` | O maior número. |
| `MÁXIMOSES(intervalo_máximo; intervalo1; critério1; …)` | `MAXIFS` | O maior número que atende aos critérios. |
| `MED(núm1; núm2; …)` | `MEDIAN` | O número do meio. |
| `MODO(núm1; núm2; …)` | `MODE` | O número que mais se repete. |
| `MODO.ÚNICO(núm1; núm2; …)` | `MODE.SNGL` | O mesmo que MODO. |
| `MAIOR(intervalo; posição)` | `LARGE` | O maior número em uma posição, como o 2º maior. |
| `MENOR(intervalo; posição)` | `SMALL` | O menor número em uma posição, como o 2º menor. |
| `ORDEM(número; intervalo; crescente)` | `RANK` | Posição de um número na lista. |
| `ORDEM.EQ(número; intervalo; crescente)` | `RANK.EQ` | O mesmo que ORDEM. |
| `DESVPAD(núm1; núm2; …)` | `STDEV` | Desvio padrão de uma amostra. |
| `DESVPAD.A(núm1; núm2; …)` | `STDEV.S` | O mesmo que DESVPAD. |
| `DESVPADP(núm1; núm2; …)` | `STDEVP` | Desvio padrão da população inteira. |
| `DESVPAD.P(núm1; núm2; …)` | `STDEV.P` | O mesmo que DESVPADP. |
| `VAR(núm1; núm2; …)` | `VAR` | Variância de uma amostra. |
| `VAR.A(núm1; núm2; …)` | `VAR.S` | O mesmo que VAR. |
| `VARP(núm1; núm2; …)` | `VARP` | Variância da população inteira. |
| `VAR.P(núm1; núm2; …)` | `VAR.P` | O mesmo que VARP. |
| `PERCENTIL(intervalo; k)` | `PERCENTILE` | O valor abaixo do qual fica uma parte dos números, como 0,9 para 90%. |
| `PERCENTIL.INC(intervalo; k)` | `PERCENTILE.INC` | O mesmo que PERCENTIL. |
| `QUARTIL(intervalo; quarto)` | `QUARTILE` | O valor que separa um quarto dos números, de 0 a 4. |
| `QUARTIL.INC(intervalo; quarto)` | `QUARTILE.INC` | O mesmo que QUARTIL. |
| `MÉDIA.GEOMÉTRICA(núm1; núm2; …)` | `GEOMEAN` | Média geométrica, usada em taxas de crescimento. |
| `CORREL(intervalo1; intervalo2)` | `CORREL` | Quanto duas listas variam juntas, de -1 a 1. |
| `INCLINAÇÃO(valores_y; valores_x)` | `SLOPE` | Quanto y muda a cada unidade de x, na reta mais próxima. |
| `INTERCEPÇÃO(valores_y; valores_x)` | `INTERCEPT` | O valor de y quando x é zero, na reta mais próxima. |
| `PREVISÃO(x; valores_y; valores_x)` | `FORECAST` | Estima y para um novo x, pela reta mais próxima. |

## Financeira

| Função | Em inglês | O que faz |
|---|---|---|
| `PGTO(taxa; parcelas; valor; valor_final; no_início)` | `PMT` | A parcela de um empréstimo. |
| `IPGTO(taxa; parcela; parcelas; valor; valor_final; no_início)` | `IPMT` | Os juros dentro de uma parcela. |
| `PPGTO(taxa; parcela; parcelas; valor; valor_final; no_início)` | `PPMT` | Quanto uma parcela abate da dívida. |
| `VP(taxa; parcelas; pagamento; valor_final; no_início)` | `PV` | Quanto valem hoje os pagamentos futuros. |
| `VF(taxa; parcelas; pagamento; valor; no_início)` | `FV` | Quanto um investimento vai valer no fim. |
| `NPER(taxa; pagamento; valor; valor_final; no_início)` | `NPER` | Quantas parcelas são necessárias. |
| `TAXA(parcelas; pagamento; valor; valor_final; no_início; estimativa)` | `RATE` | Os juros por período de um empréstimo. |
| `VPL(taxa; valor1; valor2; …)` | `NPV` | Valor presente de uma série de entradas e saídas. |
| `TIR(valores; estimativa)` | `IRR` | A taxa de retorno de um investimento. |
| `EFETIVA(taxa_nominal; períodos)` | `EFFECT` | A taxa anual com os juros sobre juros. |
| `NOMINAL(taxa_efetiva; períodos)` | `NOMINAL` | A taxa anual sem os juros sobre juros. |
| `DPD(custo; valor_residual; vida_útil)` | `SLN` | Depreciação igual em todos os períodos. |

## Pesquisa

| Função | Em inglês | O que faz |
|---|---|---|
| `PROCX(valor; onde_procurar; o_que_trazer; se_não_encontrado; tipo; direção)` | `XLOOKUP` | Procura em um intervalo e traz o valor de outro. |
| `PROCV(valor; tabela; núm_coluna; aproximado)` | `VLOOKUP` | Procura na primeira coluna e traz outra. |
| `PROCH(valor; tabela; núm_linha; aproximado)` | `HLOOKUP` | Procura na primeira linha e traz outra. |
| `PROC(valor; onde_procurar; o_que_trazer)` | `LOOKUP` | Procura em uma lista em ordem crescente. |
| `ÍNDICE(intervalo; núm_linha; núm_coluna)` | `INDEX` | A célula em uma posição do intervalo. |
| `CORRESP(valor; intervalo; tipo)` | `MATCH` | A posição de um valor no intervalo. Use tipo 0 para valor igual. |
| `CORRESPX(valor; intervalo; tipo; direção)` | `XMATCH` | A posição de um valor igual no intervalo. |
| `ESCOLHER(posição; valor1; valor2; …)` | `CHOOSE` | O valor de uma posição da lista. |
| `LIN(célula)` | `ROW` | O número da linha. Sem argumento, a da própria fórmula. |
| `COL(célula)` | `COLUMN` | O número da coluna. Sem argumento, a da própria fórmula. |
| `LINS(intervalo)` | `ROWS` | Quantas linhas há no intervalo. |
| `COLS(intervalo)` | `COLUMNS` | Quantas colunas há no intervalo. |

## Data e hora

| Função | Em inglês | O que faz |
|---|---|---|
| `HOJE()` | `TODAY` | A data de hoje. |
| `AGORA()` | `NOW` | A data e a hora de agora. |
| `DATA(ano; mês; dia)` | `DATE` | Monta uma data. |
| `TEMPO(hora; minuto; segundo)` | `TIME` | Monta uma hora. |
| `DATA.VALOR(texto)` | `DATEVALUE` | Converte um texto, como "23/12/2026", em data. |
| `ANO(data)` | `YEAR` | O ano de uma data. |
| `MÊS(data)` | `MONTH` | O mês de uma data, de 1 a 12. |
| `DIA(data)` | `DAY` | O dia de uma data. |
| `HORA(hora)` | `HOUR` | A hora, de 0 a 23. |
| `MINUTO(hora)` | `MINUTE` | Os minutos, de 0 a 59. |
| `SEGUNDO(hora)` | `SECOND` | Os segundos, de 0 a 59. |
| `DIA.DA.SEMANA(data; tipo)` | `WEEKDAY` | O dia da semana. Com tipo 2, segunda é 1. |
| `NÚMSEMANA(data; tipo)` | `WEEKNUM` | O número da semana no ano. Com tipo 2, ela começa na segunda. |
| `NÚMSEMANAISO(data)` | `ISOWEEKNUM` | O número da semana no padrão internacional. |
| `DATAM(data; meses)` | `EDATE` | A mesma data, meses depois. |
| `FIMMÊS(data; meses)` | `EOMONTH` | O último dia do mês, meses depois. |
| `DIAS(data_final; data_inicial)` | `DAYS` | Dias entre duas datas. |
| `DATADIF(data_inicial; data_final; unidade)` | `DATEDIF` | Tempo completo entre datas: "Y" em anos, "M" em meses, "D" em dias. |
| `FRAÇÃOANO(data_inicial; data_final; base)` | `YEARFRAC` | O tempo entre duas datas, em anos. |
| `DIATRABALHOTOTAL(data_inicial; data_final; feriados)` | `NETWORKDAYS` | Dias úteis entre duas datas. |
| `DIATRABALHO(data_inicial; dias; feriados)` | `WORKDAY` | A data depois de tantos dias úteis. |

## Texto

| Função | Em inglês | O que faz |
|---|---|---|
| `TEXTO(valor; formato)` | `TEXT` | Escreve um número ou uma data com um formato, como "dd/mm/aaaa" ou "#.##0,00". |
| `VALOR(texto)` | `VALUE` | Converte um texto, como "1.234,50", em número. |
| `CONCATENAR(texto1; texto2; …)` | `CONCATENATE` | Junta textos. |
| `CONCAT(texto1; texto2; …)` | `CONCAT` | Junta textos e intervalos. |
| `UNIRTEXTO(separador; ignorar_vazias; texto1; …)` | `TEXTJOIN` | Junta textos com um separador. |
| `ESQUERDA(texto; quantidade)` | `LEFT` | Primeiros caracteres. |
| `DIREITA(texto; quantidade)` | `RIGHT` | Últimos caracteres. |
| `EXT.TEXTO(texto; início; quantidade)` | `MID` | Caracteres do meio. |
| `NÚM.CARACT(texto)` | `LEN` | Quantidade de caracteres. |
| `PROCURAR(procurado; texto; início)` | `FIND` | Posição de um trecho, diferenciando maiúsculas. |
| `LOCALIZAR(procurado; texto; início)` | `SEARCH` | Posição de um trecho, sem diferenciar maiúsculas. |
| `SUBSTITUIR(texto; antigo; novo; ocorrência)` | `SUBSTITUTE` | Troca um trecho do texto. |
| `MUDAR(texto; início; quantidade; novo)` | `REPLACE` | Troca os caracteres de uma posição. |
| `MAIÚSCULA(texto)` | `UPPER` | Converte em maiúsculas. |
| `MINÚSCULA(texto)` | `LOWER` | Converte em minúsculas. |
| `PRI.MAIÚSCULA(texto)` | `PROPER` | Primeira letra de cada palavra em maiúscula. |
| `ARRUMAR(texto)` | `TRIM` | Remove espaços sobrando. |
| `TIRAR(texto)` | `CLEAN` | Remove quebras de linha e caracteres invisíveis. |
| `REPT(texto; vezes)` | `REPT` | Repete um texto. |
| `EXATO(texto1; texto2)` | `EXACT` | Compara textos diferenciando maiúsculas. |
| `CARACT(número)` | `CHAR` | O caractere de um código. 10 é a quebra de linha. |
| `CÓDIGO(texto)` | `CODE` | O código do primeiro caractere. |

## Informação

| Função | Em inglês | O que faz |
|---|---|---|
| `ÉCÉL.VAZIA(valor)` | `ISBLANK` | Verdadeiro se a célula estiver vazia. |
| `ÉNÚM(valor)` | `ISNUMBER` | Verdadeiro se for um número. |
| `ÉTEXTO(valor)` | `ISTEXT` | Verdadeiro se for um texto. |
| `É.NÃO.TEXTO(valor)` | `ISNONTEXT` | Verdadeiro se não for um texto. |
| `ÉLÓGICO(valor)` | `ISLOGICAL` | Verdadeiro se for verdadeiro ou falso. |
| `ÉPAR(número)` | `ISEVEN` | Verdadeiro se for par. |
| `ÉIMPAR(número)` | `ISODD` | Verdadeiro se for ímpar. |
| `ÉERROS(valor)` | `ISERROR` | Verdadeiro se for um erro. |
| `ÉERRO(valor)` | `ISERR` | Verdadeiro se for um erro diferente de #N/D. |
| `É.NÃO.DISP(valor)` | `ISNA` | Verdadeiro se for o erro #N/D. |
| `NÃO.DISP()` | `NA` | O erro #N/D, que os gráficos pulam. |
