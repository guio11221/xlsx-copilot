# 012. Gráficos

**Decisão.** Um gráfico pertence a uma aba e aponta para intervalos de células. O
aplicativo o desenha em SVG, e o arquivo exportado leva um gráfico nativo do Excel.

**Por quê.** Uma imagem não acompanharia os dados nem poderia ser editada no Excel.

## Documento

- **Fica preso a uma célula** (`at`, mais uma distância em pixels) e tem tamanho
  próprio. Inserir linhas acima o empurra; mudar a largura de uma coluna não o deforma.
- **Os intervalos são textos como `B2:B10` ou `Vendas!B2:B10`**, sem `$`. Eles
  acompanham linhas inseridas, células movidas e abas renomeadas pelo mesmo código
  que ajusta as fórmulas.
- Uma série cujas células foram excluídas sai do gráfico.
- `core` entrega o gráfico com os valores já lidos. A tela e o `writer` partem dele,
  e por isso mostram o mesmo.

## Gravação e leitura

- O ExcelJS não grava gráficos. O `writer` os acrescenta ao arquivo pronto, com o
  `jszip`, e só quando há algum.
- O arquivo leva também os valores calculados, para programas que não recalculam.
- Ao abrir, o que muda de aparência é avisado como gráfico simplificado, e o que não
  dá para mostrar, como gráfico que ficou de fora.

## Tela

- O desenho é nosso (`apps/ide/src/chart/plot.ts`), sem biblioteca. As contas não
  dependem do React e são testadas à parte.
- As cores padrão foram conferidas para daltonismo. Depois da oitava elas se repetem
  mais escuras.
- Ao criar com uma célula só selecionada, a região em volta é usada, sem o título da
  planilha e sem a linha de total. Com uma área selecionada, vale a área.
- Mover ou redimensionar só muda o documento ao soltar, para ser um passo do desfazer.

## Limites conhecidos

- Não há dois tipos no mesmo gráfico, segundo eixo, linhas de tendência, 3D nem
  limites de eixo escolhidos à mão. Ao abrir um arquivo com isso, o gráfico vem
  simplificado, com aviso.
- Radar, ações, superfície e bolhas não vêm. Abas que são só um gráfico, também não.
- Pizza e rosca mostram uma série.
- O texto e as medidas dos eixos são escolhidos por cada programa, e podem diferir um
  pouco entre o aplicativo e o Excel.
