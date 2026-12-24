# 003. Fórmulas

O `core` tem um motor próprio, que lê e calcula as fórmulas. Ele aceita uma lista fechada
de funções, descrita em `packages/core/src/formula/functions.ts`.

O aplicativo precisa dos resultados para mostrar a planilha, e o arquivo os leva gravados,
porque alguns programas não recalculam ao abrir. O HyperFormula faria mais, mas a licença
é GPLv3 ou comercial. A lista é fechada também por segurança: `WEBSERVICE`, por exemplo,
poderia enviar dados para fora quando alguém abrisse o arquivo.

O Excel recalcula tudo ao abrir, então é ele quem tem razão quando os resultados divergem.

## Onde fica cada coisa

`evaluate.ts` percorre a fórmula e entrega os argumentos já calculados. As contas ficam em
`aggregate`, `conditional`, `statistics`, `lookup`, `date-functions` e `text-functions`,
que não sabem como a fórmula foi escrita. `range-view.ts` é o jeito como uma função
enxerga um intervalo: ele só percorre as células preenchidas, para `A1:A1048576` não
custar um milhão de leituras.

## O que recusamos

Só é aceita uma fórmula que o Excel abra. `COUNTIF(5,">1")`, ou um critério sem o seu par,
fariam o Excel dizer que o arquivo precisa de reparo.

Funções mais novas que o formato, como `XLOOKUP`, levam `_xlfn.` no arquivo. Elas estão
marcadas com `isNew`, e o prefixo só existe no `writer` e no `reader`.

## Outros comportamentos

A busca exata cria um índice na segunda vez que usa a mesma lista. Sem ele, uma coluna com
milhares de `VLOOKUP` levaria minutos.

`TODAY` e `NOW` usam o relógio do computador. As fórmulas que dependem delas são marcadas
com `isDaily`, para a leitura de um arquivo não acusar diferença com o resultado antigo.

Em um critério, `31/12/2025` é lido como dia/mês/ano.

## A função TEXTO

Os formatos das células são gravados em inglês e o Excel os traduz. Com o código de
`TEXT(A1,"dd/mm/aaaa")` isso não acontece: ele é lido no idioma do computador de quem abre
o arquivo.

Seguimos o Excel em português. `aaaa` é o ano, a vírgula é o decimal, e `yyyy` sai como
texto. Aceitar `yyyy` esconderia um erro que só apareceria no Excel. A consequência é que
um arquivo nosso com `TEXT` não funciona direito em um Excel de outro idioma, e não há
código que sirva para todos.

Um arquivo feito em inglês tem os códigos traduzidos na leitura, com aviso (`textCode`).
Como o arquivo não diz o idioma, vale aquele em que mais fórmulas dão o resultado gravado.
Um código que vem de outra célula fica como está; se o resultado mudar, o relatório acusa.

## O que falta

- Resultados que se espalham por várias células, como os de `FILTER` e `SORT`.
- `OFFSET` e `INDIRECT`, que só dizem de que células dependem depois de calculadas.

Contas com intervalos inteiros, como `SUMPRODUCT((A1:A9="x")*B1:B9)`, são feitas célula a célula.
`SUBTOTAL` é calculada depois do filtro, porque depende das linhas que ele esconde. `RAND` e
`NOW` mudam a cada edição, como no Excel.

Em cerca de 400 fórmulas comparadas com o LibreOffice, as diferenças ficaram no nome de
alguns erros e em casos raros, em que seguimos o que a Microsoft documenta: `0^0` é
`#NUM!`, `SUM` ignora valores lógicos vindos de células, e `DATE(126,1,1)` é 2026. Também
são erros aqui, e não lá, `ATAN2(0,0)`, `MROUND(7,-3)`, `GEOMEAN` com zero e `EFFECT` com taxa zero.
