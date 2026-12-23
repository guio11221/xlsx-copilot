# 014. Ícones

Os ícones são desenhados para o aplicativo, em `apps/ide/src/icons`. Até a versão 0.8
vinham de um pacote da Microsoft, e o programa ficava com a cara de qualquer outro.

O traço é escuro, e só a parte que a ação muda é verde. O que remove é vermelho. Isso
permite distinguir inserir de excluir sem ler o nome. Os cantos são retos, como os de uma
célula, e as letras são as do português: N, I e S.

Cada ícone é desenhado para um tamanho (12, 16, 20 ou 32), com traço de 1 pixel alinhado à
tela, e nunca é escalado. Para outro tamanho, faz-se outro desenho.

As cores são classes do CSS, e por isso a barra lateral escura só troca três variáveis. O
nome do ícone diz o que ele faz no programa: `insertRow` pode mudar de aparência sem mudar
de nome. Para leitores de tela o ícone é decorativo, e o nome do botão vem do texto ou do
`aria-label`.
