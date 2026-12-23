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
| `SEERRO(valor; se_erro)` | `IFERROR` | Troca um erro por outro valor. |
| `SENÃODISP(valor; se_não_encontrado)` | `IFNA` | Troca o erro #N/D por outro valor. |
| `E(teste1; teste2; …)` | `AND` | Verdadeiro se todos forem verdadeiros. |
| `OU(teste1; teste2; …)` | `OR` | Verdadeiro se algum for verdadeiro. |
| `NÃO(teste)` | `NOT` | Inverte verdadeiro e falso. |

## Matemática

| Função | Em inglês | O que faz |
|---|---|---|
| `SOMA(núm1; núm2; …)` | `SUM` | Soma os números. |
| `SOMASE(intervalo; critério; intervalo_soma)` | `SUMIF` | Soma o que atende a um critério. |
| `SOMASES(intervalo_soma; intervalo1; critério1; …)` | `SUMIFS` | Soma o que atende a vários critérios. |
| `SOMARPRODUTO(intervalo1; intervalo2; …)` | `SUMPRODUCT` | Multiplica célula a célula e soma. |
| `MULT(núm1; núm2; …)` | `PRODUCT` | Multiplica os números. |
| `ARRED(número; casas)` | `ROUND` | Arredonda. |
| `ARREDONDAR.PARA.CIMA(número; casas)` | `ROUNDUP` | Arredonda afastando do zero. |
| `ARREDONDAR.PARA.BAIXO(número; casas)` | `ROUNDDOWN` | Arredonda em direção ao zero. |
| `INT(número)` | `INT` | Arredonda para baixo até um inteiro. |
| `ABS(número)` | `ABS` | Valor sem o sinal. |
| `MOD(número; divisor)` | `MOD` | Resto da divisão. |
| `POTÊNCIA(número; expoente)` | `POWER` | Eleva a uma potência. |
| `RAIZ(número)` | `SQRT` | Raiz quadrada. |
| `PGTO(taxa; parcelas; valor; valor_final; no_início)` | `PMT` | A parcela de um empréstimo. |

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
| `MAIOR(intervalo; posição)` | `LARGE` | O maior número em uma posição, como o 2º maior. |
| `MENOR(intervalo; posição)` | `SMALL` | O menor número em uma posição, como o 2º menor. |
| `ORDEM(número; intervalo; crescente)` | `RANK` | Posição de um número na lista. |

## Pesquisa

| Função | Em inglês | O que faz |
|---|---|---|
| `PROCX(valor; onde_procurar; o_que_trazer; se_não_encontrado; tipo; direção)` | `XLOOKUP` | Procura em um intervalo e traz o valor de outro. |
| `PROCV(valor; tabela; núm_coluna; aproximado)` | `VLOOKUP` | Procura na primeira coluna e traz outra. |
| `PROCH(valor; tabela; núm_linha; aproximado)` | `HLOOKUP` | Procura na primeira linha e traz outra. |
| `ÍNDICE(intervalo; núm_linha; núm_coluna)` | `INDEX` | A célula em uma posição do intervalo. |
| `CORRESP(valor; intervalo; tipo)` | `MATCH` | A posição de um valor no intervalo. Use tipo 0 para valor igual. |

## Data e hora

| Função | Em inglês | O que faz |
|---|---|---|
| `HOJE()` | `TODAY` | A data de hoje. |
| `AGORA()` | `NOW` | A data e a hora de agora. |
| `DATA(ano; mês; dia)` | `DATE` | Monta uma data. |
| `TEMPO(hora; minuto; segundo)` | `TIME` | Monta uma hora. |
| `ANO(data)` | `YEAR` | O ano de uma data. |
| `MÊS(data)` | `MONTH` | O mês de uma data, de 1 a 12. |
| `DIA(data)` | `DAY` | O dia de uma data. |
| `HORA(hora)` | `HOUR` | A hora, de 0 a 23. |
| `MINUTO(hora)` | `MINUTE` | Os minutos, de 0 a 59. |
| `SEGUNDO(hora)` | `SECOND` | Os segundos, de 0 a 59. |
| `DIA.DA.SEMANA(data; tipo)` | `WEEKDAY` | O dia da semana. Com tipo 2, segunda é 1. |
| `DATAM(data; meses)` | `EDATE` | A mesma data, meses depois. |
| `FIMMÊS(data; meses)` | `EOMONTH` | O último dia do mês, meses depois. |
| `DIAS(data_final; data_inicial)` | `DAYS` | Dias entre duas datas. |
| `DATADIF(data_inicial; data_final; unidade)` | `DATEDIF` | Tempo completo entre datas: "Y" em anos, "M" em meses, "D" em dias. |
| `DIATRABALHOTOTAL(data_inicial; data_final; feriados)` | `NETWORKDAYS` | Dias úteis entre duas datas. |
| `DIATRABALHO(data_inicial; dias; feriados)` | `WORKDAY` | A data depois de tantos dias úteis. |

## Texto

| Função | Em inglês | O que faz |
|---|---|---|
| `TEXTO(valor; formato)` | `TEXT` | Escreve um número ou uma data com um formato, como "dd/mm/aaaa" ou "#.##0,00". |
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
| `MAIÚSCULA(texto)` | `UPPER` | Converte em maiúsculas. |
| `MINÚSCULA(texto)` | `LOWER` | Converte em minúsculas. |
| `PRI.MAIÚSCULA(texto)` | `PROPER` | Primeira letra de cada palavra em maiúscula. |
| `ARRUMAR(texto)` | `TRIM` | Remove espaços sobrando. |
| `REPT(texto; vezes)` | `REPT` | Repete um texto. |
| `EXATO(texto1; texto2)` | `EXACT` | Compara textos diferenciando maiúsculas. |

## Informação

| Função | Em inglês | O que faz |
|---|---|---|
| `ÉCÉL.VAZIA(valor)` | `ISBLANK` | Verdadeiro se a célula estiver vazia. |
| `ÉNÚM(valor)` | `ISNUMBER` | Verdadeiro se for um número. |
| `ÉTEXTO(valor)` | `ISTEXT` | Verdadeiro se for um texto. |
| `ÉERROS(valor)` | `ISERROR` | Verdadeiro se for um erro. |
| `É.NÃO.DISP(valor)` | `ISNA` | Verdadeiro se for o erro #N/D. |
