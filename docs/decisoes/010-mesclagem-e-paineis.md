# 010. Mesclagem, quebra de texto e painéis congelados

**Decisão.** A aba ganha `merges`, `frozen` e `rowHeights`, e o estilo ganha
`wrap`. São recursos só de aparência: nenhum muda o resultado de uma fórmula.

**Por quê.** Quase toda planilha pronta tem um título mesclado e o cabeçalho
congelado. Perder isso ao abrir um arquivo o deixava irreconhecível.

## Mesclagem

- **O conteúdo fica na primeira célula, e as outras têm de estar vazias.** Um
  valor escondido continuaria entrando nas somas sem ninguém ver.
- As células escondidas podem ter borda, porque o arquivo guarda a borda da
  direita e a de baixo nas células das pontas. Sem uma própria, vale a da
  primeira. A tela (`mergedCell`) e o `writer` seguem a mesma regra.
- Uma tabela não aceita mesclagem: cada célula dela é um campo de uma linha.
- Há um teto de 200 mil células mescladas por aba, porque o arquivo grava uma a uma.
- `document/merges.ts` acompanha linhas inseridas, excluídas e movidas. **Uma
  edição que cortaria uma área ao meio é recusada.**
- A seleção é corrigida ao ser lida (`fitSelection`), e não ao ser gravada. Assim
  ela continua certa depois de desfazer.

## Quebra de texto

- A divisão em linhas é nossa (`grid/wrap.ts`), porque a altura da linha precisa
  ser conhecida antes de desenhar. Usa a largura com zoom de 100%, para o zoom não
  mudar onde o texto quebra.
- Como no Excel, uma área mesclada não aumenta a linha. É por isso que
  `rowHeights` existe: sem ela, um texto quebrado em uma área mesclada viria cortado.
- Alt+Enter insere uma quebra e liga `wrap`. O campo de digitação é um
  `textarea`, já que um `input` apaga as quebras.

## Painéis congelados

- A grade continua com uma rolagem só. As partes paradas são cópias das camadas,
  presas com `position: sticky` por cima da parte que rola.
- O campo de digitação é único e fica fora dos painéis, para não perder o foco
  quando a seleção passa de um para outro.
- Em uma janela pequena, congela só o que couber em 80% dela, para sempre sobrar o
  que rolar.

## Limites conhecidos

- O texto fica sempre embaixo na célula; não há alinhamento vertical.
- Ao abrir um arquivo, a altura automática pode diferir em alguns pixels da do
  Excel, porque cada programa mede o texto de um jeito.
