# 017. Filtro e linhas ocultas

O documento guarda o que cada coluna filtrada deve mostrar, e não quais linhas estão
escondidas. As linhas são calculadas a cada edição, com os resultados das fórmulas. Assim o
filtro continua certo quando um valor muda, e a API pode pedir um filtro sem saber em que
linhas os dados vão cair.

O Excel só refaz o filtro quando alguém pede. Aqui ele vale sempre, e o rodapé avisa quando
uma linha some por causa de uma edição.

O critério é o texto que a célula mostra, sem diferença entre maiúsculas e minúsculas. É
assim que o `.xlsx` guarda a lista de valores. As datas são a exceção: no arquivo elas são
gravadas por ano, mês e dia, como o Excel espera.

## Editar com um filtro

Colar, preencher, formatar e apagar pulam as linhas escondidas. O Excel também pula em
quase todos os casos, menos ao colar, quando escreve por cima do que não se vê. Mesclar e
recortar são recusados se houver linhas escondidas no meio.

Classificar move a lista inteira, inclusive o que está escondido. Do contrário, a ordem
ficaria misturada quando o filtro fosse limpo.

## Ao abrir um arquivo

Um filtro do Excel pode ter regras que não temos, como "maior que 10" ou uma cor. O leitor
olha as linhas que ficaram à vista e monta a lista de valores. Se essa lista esconder
exatamente as mesmas linhas, ela é usada. Se não, as linhas continuam ocultas, sem o
critério, e isso entra na lista de diferenças.

## Limites

- Há um filtro por aba, e ele não guarda condições, só valores.
- Fórmulas somam também as linhas escondidas. `SUBTOTAL`, que as ignora, ainda não existe.
