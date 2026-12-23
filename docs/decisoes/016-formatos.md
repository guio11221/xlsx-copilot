# 016. Formatos de número e horas

Além dos formatos simples (número, moeda, porcentagem e data), o documento aceita
`{ "type": "custom", "code": "…" }`, com qualquer código de formato do Excel. O motor tem um
interpretador desses códigos, em `core/src/excel`.

Sem isso, abrir uma planilha de outra pessoa trocava horas por números e formatos por outros
parecidos. Uma lista de formatos nossos nunca alcançaria os que já existem por aí.

`format-code.ts` lê o código e recusa o que o Excel trataria como arquivo danificado.
`format-value.ts` escreve o valor, com vírgula decimal e meses em português.
`format-edit.ts` muda as casas decimais e traduz o código: o arquivo guarda `yyyy` e `0.00`, e
o aplicativo mostra `aaaa` e `0,00`, como o Excel em português.

## Horas

Uma hora é um número, em dias, como no arquivo. Não existe um tipo de hora: quem diz que 0,5
é meio-dia é o formato. Por comodidade, o documento também aceita os textos `14:30` e
`2026-12-23T14:30`. O tipo `date` continua sendo só a data, e uma data com hora usa `custom`.

Totais usam `[h]:mm`. Em `hh:mm`, 25 horas aparecem como 01:00, um erro comum em folhas de
ponto. O aplicativo escolhe `[h]:mm` sozinho em somas e diferenças novas.

## Ao abrir um arquivo

Um código só vira um dos formatos simples se mostrar tudo do mesmo jeito. O que se compara é
o resultado, e não o texto do código: `"R$"\ #,##0.00` vira moeda porque mostra o mesmo.
`0.00` continua personalizado, porque o nosso formato de número separa os milhares.

O arredondamento é feito sobre os algarismos, em texto. Multiplicar por 100 traria erro
binário, e 1,005 sairia 1,00.

## Limites

- Calendários de outros países (`b`, `g`) não são lidos. A célula mostra o número, com aviso.
- Horas negativas aparecem como `########`, como no Excel.
- `_x` deixa um espaço comum, e não um da largura exata de `x`.

Comparamos 79 códigos, com 25 valores cada, com o LibreOffice. Sobraram diferenças
escolhidas: datas antes de março de 1900 e horas negativas, em que seguimos o Excel, segundos
arredondados em vez de cortados, e o sinal de menos em partes com condição, que nunca
escondemos.
