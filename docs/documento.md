# O documento

Uma planilha é descrita por um JSON, chamado no código de WorkbookSpec. É o que o
aplicativo guarda dentro do `.xlsx`, exporta como modelo e o que a [API](api.md) recebe.

```json
{ "version": 1, "sheets": [{ "name": "Vendas", "blocks": [], "cells": {} }] }
```

Cada aba junta duas coisas. Os blocos são tabelas, textos e totais, que se movem quando a
tabela cresce. As células livres ficam em um endereço fixo, como em qualquer planilha.
Para gerar relatórios com uma quantidade variável de linhas, use blocos.

Campos desconhecidos são recusados, para um erro de digitação não passar em silêncio. A
lista exata, com todos os limites, é o JSON Schema de `GET /v1/schema`. Há um exemplo
completo em [exemplos/vendas.json](../exemplos/vendas.json).

## Blocos

Todo bloco tem um `id`, único na aba, e uma posição: `at` com uma célula (`"A3"`) ou
`below` com o `id` do bloco de cima. `gap` deixa linhas vazias entre os dois.

### Tabela

```json
{ "id": "vendas", "type": "table", "at": "A3",
  "columns": [
    { "key": "produto", "header": "Produto", "type": "text" },
    { "key": "qtd", "header": "Qtd", "type": "number" },
    { "key": "preco", "header": "Preço", "type": "currency", "currency": "BRL", "width": 14 },
    { "key": "total", "header": "Total", "type": "formula", "formula": "{qtd} * {preco}",
      "format": { "type": "currency", "currency": "BRL" } }
  ],
  "rows": [{ "produto": "Caneta", "qtd": 10, "preco": 2.5 }] }
```

As linhas usam a `key` de cada coluna. Um valor ausente ou `null` deixa a célula vazia, e
uma coluna de fórmula não recebe valor. A `key` só tem letras sem acento, números e `_`.

Os tipos são `text`, `boolean`, `formula` e os dos [formatos](#formatos), com os mesmos campos.
Um número em uma coluna de texto é um erro, e não uma conversão: envie `"00123"` com aspas.

A fórmula de uma coluna usa os nomes entre chaves e só lê a própria linha. `style` muda a
aparência dos dados da coluna, e `width` é a largura em caracteres. Sem ela, a coluna se
ajusta ao conteúdo.

### Total

```json
{ "id": "soma", "type": "summary", "below": "vendas", "column": "total", "fn": "sum", "label": "Total" }
```

`fn` é `sum`, `average`, `count`, `min` ou `max`. O valor sai embaixo da coluna, e o rótulo,
na primeira coluna da tabela. Se `below` for outro total, diga a tabela em `table`.

### Texto

```json
{ "id": "titulo", "type": "text", "at": "A1", "text": "Vendas de dezembro", "style": "title" }
```

`style` é `title`, que é o padrão, `subtitle` ou `note`.

## Células livres

```json
"cells": {
  "A1": { "value": "Janeiro", "style": { "bold": true, "fill": "#DDEBF7" } },
  "B1": { "value": 1200, "format": { "type": "currency", "currency": "BRL" } },
  "B2": { "formula": "IF(B1>1000,B1*0.1,0)" }
}
```

Uma célula tem `value` ou `formula`. Só com `style`, ela pode ficar em cima de um bloco, para
pintar uma célula de uma tabela, por exemplo.

As fórmulas usam nomes em inglês e vírgula entre os argumentos, e podem ler outras abas:
`Taxas!B1` ou `'Taxas de maio'!B1`. Veja a [lista de funções](funcoes.md). Escreva `XLOOKUP`,
sem o prefixo `_xlfn.`, que é posto na gravação.

O formato dentro de `TEXT` é o único escrito em português, como em
`TEXT(A1,"dd/mm/aaaa")`, porque o Excel o lê no idioma de quem abre o arquivo.

## A aba

| Campo | Exemplo | O que faz |
|---|---|---|
| `columnWidths` | `{ "A": 24 }` | Largura das colunas, em caracteres |
| `rowHeights` | `{ "1": 30 }` | Altura das linhas, em pontos. Sem ela, acompanha o conteúdo |
| `merges` | `["A1:D1"]` | Mescla cada área. O conteúdo fica na primeira célula; nas outras, é um erro |
| `frozen` | `{ "rows": 1, "cols": 0 }` | Mantém as primeiras linhas e colunas paradas ao rolar |
| `hidden` | `{ "rows": ["5:8"], "columns": ["C"] }` | Oculta linhas e colunas. Cada lista é opcional |
| `filter` | [veja abaixo](#filtro) | Liga o filtro em uma área |
| `conditionalFormats` | [veja abaixo](#formatação-condicional) | Muda a aparência conforme o valor |
| `validations` | [veja abaixo](#validação) | Limita o que pode ser digitado |
| `charts` | [veja abaixo](#gráficos) | Gráficos do Excel, que continuam editáveis nele |

Tabelas não podem ter células mescladas. As de uma área mesclada contam no limite de
células do documento.

### Filtro

```json
"filter": { "range": "A3:D40", "columns": { "B": ["Norte", "Sul"] } }
```

A primeira linha de `range` tem os títulos. `columns` diz o que cada coluna filtrada deve
mostrar, com o texto como ele aparece na célula: `"R$ 12,50"`, e não `12.5`. `""` são as
vazias. Com `{}`, os botões aparecem e nada é escondido.

As linhas ocultas são calculadas na gravação, então não as repita em `hidden`. Um gráfico
não mostra os dados de linhas e colunas ocultas, como no Excel.

### Formatação condicional

```json
"conditionalFormats": [
  { "range": "B2:B50", "type": "compare", "operator": "greater", "value": "100", "style": { "fill": "#C6EFCE" } },
  { "range": "A2:D50", "type": "formula", "formula": "$D2=\"Atrasado\"", "style": { "color": "#C00000", "bold": true } },
  { "range": "C2:C50", "type": "scale", "colors": ["#F8696B", "#FFEB84", "#63BE7B"] }
]
```

| `type` | Vale para | Campos |
|---|---|---|
| `compare` | valores | `operator`, `value` e, em `between` e `notBetween`, `other` |
| `text` | textos | `operator` (`contains`, `notContains`, `beginsWith`, `endsWith`), `text` |
| `top` | os maiores | `count`; `percent` conta em %, `bottom` pega os menores |
| `average` | acima da média | `below` para os abaixo |
| `duplicate` | repetidos | `unique` para os que aparecem uma vez |
| `blank` | vazias | `filled` para as preenchidas |
| `error` | erros | |
| `formula` | onde ela dá verdadeiro | `formula` |
| `scale` | números | `colors`, duas ou três, do menor ao maior |
| `bar` | números | `color` |

Os operadores são `equal`, `notEqual`, `greater`, `greaterOrEqual`, `less`, `lessOrEqual`,
`between` e `notBetween`. `value`, `other` e `formula` são fórmulas em inglês, sem o `=`: um texto
vai entre aspas (`"\"Sul\""`) e uma data é `DATE(2026,12,31)`. Escreva-as para a primeira célula do
intervalo; nas outras, os endereços sem `$` se deslocam.

A regra de cima vale mais. Com `"stop": true`, as de baixo são ignoradas onde ela valer.

### Validação

```json
"validations": [
  { "range": "D2:D50", "type": "list", "values": ["Aberto", "Pago"], "required": true },
  { "range": "E2:E50", "type": "list", "source": "Listas!$A$2:$A$20" },
  { "range": "F2:F50", "type": "integer", "operator": "between", "value": "1", "other": "10",
    "error": { "title": "Quantidade", "text": "De 1 a 10." } }
]
```

`type` pode ser `list`, `integer`, `number`, `date`, `time`, `length` (tamanho do texto) ou
`formula`. `prompt` aparece ao selecionar a célula, e `error`, ao digitar algo inválido. O valor é
recusado, a não ser com `"level": "warning"` ou `"information"`, que só avisam.

Duas validações não podem valer para a mesma célula. As opções de `values` não podem ter
vírgula e somam até 255 caracteres; para listas maiores, use `source`. Os valores do próprio
documento não são conferidos na gravação.

## Aparência

| Campo de `style` | Valores |
|---|---|
| `bold`, `italic`, `underline`, `strike` | `true` ou `false` |
| `font` | Nome da letra. Ela precisa existir no computador de quem abrir o arquivo |
| `fontSize` | De 6 a 96 |
| `color`, `fill` | Cor do texto e do fundo, como `"#1F4E78"` |
| `align` | `left`, `center` ou `right` |
| `verticalAlign` | `top`, `middle` ou `bottom` |
| `wrap` | `true` quebra o texto em várias linhas |
| `borders` | Lista com `top`, `right`, `bottom` e `left`. Vazia, tira a borda que o bloco teria |
| `borderLines` | Traço de cada lado: `{ "bottom": { "style": "double", "color": "#1F4E78" } }`. `style` é `thin`, `medium`, `thick`, `dashed`, `dotted` ou `double`. Só vale para lados que estão em `borders` |

## Formatos

O `format` de uma célula ou de uma coluna de fórmula é um destes:

| `type` | Outros campos | Exemplo |
|---|---|---|
| `number` | `decimals` | 1.234,5 com `decimals` 1. Sem o campo, 1234,5 |
| `currency` | `currency` (`BRL`, `USD` ou `EUR`) e `decimals` | R$ 1.234,50 |
| `percent` | `decimals` | 0.125 vira 12,50%, ou 12,5% com `decimals` 1 |
| `date` | | `"2026-12-23"` vira 23/12/2026 |
| `custom` | `code` | O que o código mandar |

O `code` é um código de formato do Excel:

```json
"D1": { "value": "08:30", "format": { "type": "custom", "code": "hh:mm" } },
"D2": { "formula": "SUM(E1:E9)", "format": { "type": "custom", "code": "[h]:mm" } },
"D3": { "value": 12.5, "format": { "type": "custom", "code": "#,##0.0\" kg\";[Red]-#,##0.0\" kg\"" } }
```

- O código é sempre escrito em inglês, com `yyyy` e `0.00`. O Excel mostra no idioma de quem abre.
- Com um código de data ou hora, o valor pode ser `14:30`, `14:30:15`, `2026-12-23` ou
  `2026-12-23T14:30`, ou um número em dias: 0,5 é meio-dia. Use `[h]` para totais que passam de 24 horas.
- Um código que o Excel recusaria volta como `FORMAT_INVALID`.

## Gráficos

```json
"charts": [
  {
    "id": "vendas", "type": "column", "at": "E2", "title": "Vendas por mês",
    "categories": "A2:A13",
    "series": [
      { "nameFrom": "B1", "values": "B2:B13" },
      { "name": "Meta", "values": "Metas!B2:B13", "color": "#F47230" }
    ]
  }
]
```

- `type`: `column`, `bar`, `line`, `area`, `pie`, `doughnut` ou `scatter`. Pizza e
  rosca usam só a primeira série. Em `scatter`, `categories` são os valores de X.
- Um intervalo é uma linha só ou uma coluna só, sem `$`. Sem o nome da aba, vale a
  aba do gráfico.
- `at` é a célula do canto. `width` e `height` são em pixels, com padrão de 480 por 288.
- Opcionais: `stack` (`normal`, `percent`), `legend` (`top`, `right`, `bottom`,
  `left`, `none`), `labels`, `categoryTitle`, `valueTitle` e `firstAtBottom`.
- São até 200 gráficos por aba, 32 mil pontos por série e 200 mil por documento.

## Problemas

Um documento com erro volta com a lista de problemas, até 200 de uma vez. Cada um tem um
`code`, o caminho do campo e uma mensagem:

```json
{ "code": "VALUE_TYPE_MISMATCH", "path": "sheets[0].blocks[0].rows[4].qtd",
  "message": "A coluna \"Qtd\" espera um número." }
```

Os códigos que começam com `SHAPE_` são de campos ausentes, sobrando ou do tipo errado. Os
outros apontam algo que só se vê olhando o conjunto, como dois blocos sobrepostos
(`BLOCK_OVERLAP`) ou uma fórmula que depende dela mesma (`FORMULA_CIRCULAR_REFERENCE`).
Todos estão em [problem-list.ts](../packages/core/src/problem-list.ts).
