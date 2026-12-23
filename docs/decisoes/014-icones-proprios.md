# 014. Ícones próprios

**Decisão.** Os ícones da IDE são desenhados para ela, em `ide/src/icons`. Até a versão
0.8 vinham de um pacote da Microsoft.

**Por quê.** O projeto não usa o que pode ser nosso, e ícones comuns davam à IDE a
cara de qualquer outro programa.

## Estilo

- **Tinta com uma cor.** O desenho é escuro, e só a parte que a ação muda é verde. O
  que remove é vermelho. Assim dá para distinguir inserir de excluir sem ler.
- **Cantos retos**, como as células de uma planilha.
- **Traço de 1 pixel, sobre a grade de pixels.** Cada ícone é desenhado para um tamanho
  só (12, 16, 20 ou 32) e nunca é escalado. Para outro tamanho, faz-se outro desenho.
- **Letras em português**: N, I e S para negrito, itálico e sublinhado.

## Regras

- As cores são classes do CSS, e não valores no desenho. A barra lateral escura troca só
  três variáveis.
- O ícone é decorativo: o nome do botão vem do texto ou do `aria-label`.
- O nome diz o que o ícone faz na IDE, e não como é o desenho: `insertRow` pode
  mudar de aparência sem mudar de nome.
