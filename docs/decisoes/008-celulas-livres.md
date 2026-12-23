# 008. Células livres ao lado dos blocos

**Decisão.** Além dos blocos, uma aba tem células livres (`cells`), larguras de
coluna (`columnWidths`) e aparência (`style`). O aplicativo passa a funcionar
como o Excel: digita-se em qualquer célula.

**Por quê.** Só com blocos, qualquer conta fora de uma tabela exigia um painel.
Quem conhece o Excel espera clicar e digitar. As tabelas continuam porque são
elas que permitem à API trocar as linhas de um modelo.

## O documento

- Uma célula livre tem `value` ou `formula`, e pode ter `format` e `style`.
- **Uma célula só com `style` pode ficar sobre um bloco.** É assim que se pinta
  uma célula de uma tabela. Com conteúdo, a sobreposição é um erro.
- O estilo aplicado a uma coluna inteira de tabela fica na coluna (`style`), e
  vale para as linhas que ainda vão chegar.
- Em `cells`, as fórmulas usam endereços (`SUM(A1:A10)`). Nas tabelas, usam nomes
  de coluna (`{qtd} * {preco}`). O arquivo guarda os nomes das funções em inglês,
  e o aplicativo os mostra em português.

## Outras abas

- `Taxas!B1` lê outra aba. A árvore da fórmula guarda o nome em `sheet`; sem ele,
  o endereço é da própria aba.
- A ordem de cálculo é uma só para o documento inteiro, porque uma aba pode
  depender de outra que depende dela em outra célula.
- Toda mudança de lugar em uma aba (inserir, excluir, recortar, tabela que
  cresce) é repassada às fórmulas das outras. Renomear troca o nome nelas;
  excluir a aba as deixa com `#REF!`.
- Por isso o aplicativo recusa dois nomes iguais: não daria mais para saber de
  qual aba uma fórmula fala.

## A edição

`document/sheet-editor.ts` esconde se uma célula é livre ou de uma tabela:

- Digitar logo abaixo de uma tabela cria uma linha; ao lado dos títulos, cria
  uma coluna. Um texto como "Total" e fórmulas ficam fora.
- Uma fórmula digitada em uma tabela vale para a coluna toda.
- O primeiro valor de uma coluna de texto vazia define o tipo dela.
- Inserir, excluir, mover e copiar ajustam as fórmulas das células livres.
- **O que não dá para fazer lança `EditError`**, com a explicação mostrada ao
  usuário, e nada muda pela metade.

## Limites conhecidos

- Uma fórmula não aceita digitar colunas inteiras (`A:A`).
- Só as células livres leem outras abas. Uma coluna de tabela usa apenas as
  colunas da própria tabela.
- Não há gráficos.
- Com zoom acima de 125%, as últimas linhas da planilha (perto de 900 mil) não
  aparecem, porque o Chromium limita a altura de um elemento.
