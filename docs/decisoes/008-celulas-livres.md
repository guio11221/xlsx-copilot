# 008. Células livres

Além dos blocos, uma aba tem células livres (`cells`), larguras de coluna e aparência
(`style`). Digita-se em qualquer lugar, como no Excel.

Na primeira versão, só com blocos, qualquer conta fora de uma tabela exigia abrir um
painel. As tabelas continuam porque é por elas que a API troca as linhas de um modelo.

## No documento

Uma célula livre tem `value` ou `formula`, e pode ter `format` e `style`. Se tiver só
`style`, pode ficar em cima de um bloco, e é assim que se pinta uma célula de tabela. Com
conteúdo, a sobreposição é um erro. O estilo aplicado a uma coluna inteira fica na coluna,
para valer nas linhas que ainda vão chegar.

Em `cells`, as fórmulas usam endereços (`SUM(A1:A10)`); nas tabelas, nomes de coluna
(`{qtd} * {preco}`).

## Outras abas

`Taxas!B1` lê outra aba. A ordem de cálculo é uma só para o documento inteiro, porque uma
aba pode depender de outra que depende dela em outra célula.

Inserir, excluir ou mover células em uma aba corrige as fórmulas das outras. Renomear a
aba troca o nome nelas, e excluí-la deixa `#REF!`. É também por isso que dois nomes iguais
são recusados.

## Na edição

`document/sheet-editor.ts` esconde do resto do programa se uma célula é livre ou de uma
tabela. O que não dá para fazer lança `EditError`, com a explicação mostrada ao usuário, e
nada muda pela metade.

Digitar logo abaixo de uma tabela cria uma linha, e ao lado dos títulos, uma coluna. Textos
como "Total" e fórmulas ficam fora, porque quem os digita ali quer um total. O primeiro
valor de uma coluna de texto vazia define o tipo dela.

## Limites

- Não dá para digitar colunas inteiras em uma fórmula (`A:A`).
- Uma coluna de tabela só usa colunas da própria tabela. Para ler outra aba, a fórmula
  precisa estar em uma célula livre.
- Com zoom acima de 125%, as linhas depois da 900 mil, mais ou menos, não aparecem. O
  Chromium limita a altura de um elemento.
