# 012. Gráficos

Um gráfico pertence a uma aba e aponta para intervalos de células. O aplicativo o desenha
em SVG, e o arquivo exportado leva um gráfico nativo do Excel. Uma imagem seria mais fácil,
mas não acompanharia os dados nem poderia ser editada lá.

## No documento

O gráfico fica preso a uma célula (`at`, mais uma distância em pixels) e tem tamanho
próprio. Inserir linhas acima o empurra; alargar uma coluna não o deforma.

Os intervalos são textos como `B2:B10` ou `Vendas!B2:B10`, sem `$`. Linhas inseridas,
células movidas e abas renomeadas os atualizam pelo mesmo código que ajusta as fórmulas. Uma
série cujas células foram excluídas sai do gráfico.

O `core` entrega o gráfico com os valores já lidos. A tela e o `writer` partem dele, e por
isso mostram o mesmo. O arquivo leva também esses valores, para programas que não
recalculam.

## Na tela

O desenho é feito em `apps/ide/src/chart/plot.ts`, sem biblioteca. As contas não dependem do
React e são testadas à parte. As cores padrão foram conferidas para daltonismo; depois da
oitava elas se repetem mais escuras.

Se só uma célula estiver selecionada, o gráfico usa a região em volta, sem o título da
planilha e sem a linha de total. Mover ou redimensionar só altera o documento ao soltar o
mouse, para contar como um passo do desfazer.

## Limites

- Não há dois tipos no mesmo gráfico, segundo eixo, linha de tendência, 3D nem limites de
  eixo escolhidos à mão. Um arquivo com isso abre com o gráfico simplificado, e avisa.
- Radar, ações, superfície e bolhas não vêm, nem abas que são só um gráfico.
- Pizza e rosca mostram uma série.
- Cada programa escolhe o texto e as medidas dos eixos, e eles podem diferir um pouco entre
  o aplicativo e o Excel.
