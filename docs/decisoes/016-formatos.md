# 016. Formatos personalizados e horas

**Decisão.** Além dos formatos simples (número, moeda, porcentagem e data), o documento
aceita `{ "type": "custom", "code": "…" }`, com qualquer código de formato do Excel. O
motor tem um interpretador próprio desses códigos, em `core/src/excel`.

**Por quê.** Sem isso, abrir uma planilha alheia trocava horas por números e formatos
por outros parecidos. Uma lista de formatos nossos nunca cobriria os que já existem.

## Como funciona

- `format-code.ts` lê o código e recusa o que o Excel daria como arquivo danificado.
- `format-value.ts` escreve o valor em português: vírgula decimal e meses traduzidos.
- `format-edit.ts` muda as casas decimais e traduz o código: o arquivo guarda
  `yyyy` e `0.00`, e a IDE mostra `aaaa` e `0,00`, como o Excel em português.

## Regras

- **Horas são números, em dias**, como no arquivo. Não há um tipo de hora: quem diz que
  0,5 é meio-dia é o formato. O documento também aceita `14:30` e `2026-12-23T14:30`.
- **`date` continua sendo um texto `AAAA-MM-DD`, sem hora.** Uma data com hora usa `custom`.
- **Ao abrir um arquivo, comparamos o resultado, e não o código.** `"R$"\ #,##0.00` vira
  moeda porque mostra o mesmo. `0.00` não vira número, que separa os milhares.
- **Um total de horas usa `[h]:mm`.** Em `hh:mm`, 25 horas aparecem como 01:00, um erro
  comum em folhas de ponto. A IDE escolhe `[h]:mm` em somas e diferenças novas.
- O arredondamento é feito sobre os algarismos, em texto. Multiplicar por 100 traria erro
  binário, e 1,005 sairia 1,00.

## Limites conhecidos

- Calendários de outros países (`b`, `g`) não são lidos: a célula mostra o número, com aviso.
- Horas negativas aparecem como `########`, como no Excel.
- `_x` deixa um espaço comum, e não um da largura exata de `x`.

Conferido com o LibreOffice em 79 códigos e 25 valores. As diferenças que sobraram são
escolhas: datas antes de março de 1900, em que seguimos o Excel, horas negativas, segundos
arredondados em vez de cortados, e o sinal de menos em partes com condição, que nunca
escondemos.
