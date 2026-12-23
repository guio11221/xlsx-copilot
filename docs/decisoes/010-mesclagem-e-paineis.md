# 010. Mesclagem, quebra de texto e painéis

A aba ganhou `merges`, `frozen` e `rowHeights`, e o estilo ganhou `wrap`. Quase toda planilha
pronta tem um título mesclado e o cabeçalho congelado, e sem isso um arquivo aberto ficava
irreconhecível. Nenhum desses recursos muda o resultado de uma fórmula.

## Mesclagem

O conteúdo fica na primeira célula, e as outras têm de estar vazias. Um valor escondido
continuaria entrando nas somas sem ninguém ver.

As células escondidas podem ter borda, porque é nelas que o arquivo guarda a da direita e a
de baixo. Sem uma própria, vale a da primeira. A tela (`mergedCell`) e o `writer` seguem a
mesma regra.

Tabelas não aceitam mesclagem, já que cada célula delas é um campo de uma linha. Também há
um teto de 200 mil células mescladas por aba, porque o arquivo as grava uma a uma.

`document/merges.ts` acompanha linhas inseridas, excluídas e movidas. Uma edição que
cortaria uma área ao meio é recusada. A seleção é ajustada às áreas mescladas quando é lida
(`fitSelection`), e não quando é gravada, e assim continua certa depois de desfazer.

## Quebra de texto

A divisão em linhas é feita em `grid/wrap.ts`, e não pelo navegador, porque a altura da
linha precisa ser conhecida antes de desenhar. Ela usa a largura com zoom de 100%, para o
zoom não mudar onde o texto quebra.

Como no Excel, um texto em área mesclada não aumenta a linha. É por isso que `rowHeights`
existe: sem ela, esse texto viria cortado.

Alt+Enter insere uma quebra e liga `wrap`. O campo de digitação é um `textarea`, porque um
`input` apaga as quebras.

## Painéis congelados

A grade continua com uma rolagem só. As partes paradas são cópias das camadas, presas com
`position: sticky` por cima da parte que rola. O campo de digitação é único e fica fora dos
painéis, para não perder o foco quando a seleção passa de um para outro.

Em uma janela pequena, congela só o que couber em 80% dela, para sempre sobrar o que rolar.

## Limites

A altura automática pode diferir em alguns pixels da do Excel, porque cada programa mede o
texto de um jeito.
