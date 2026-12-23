# 002. A planilha é montada em blocos

Ampliada pela decisão 008, que acrescentou células livres ao lado dos blocos.

**Decisão.** Uma aba é uma lista de blocos (`text`, `table`, `summary`), e não
de células soltas. Cada bloco tem posição fixa (`at`) ou relativa (`below`).

**Por quê.** Fórmulas citam colunas pelo nome, como `{qtd} * {preco}`. Assim, a
API troca as linhas de um modelo e as fórmulas e os totais acompanham.

**Consequências.**

- Uma fórmula de tabela só enxerga a própria linha. Contas sobre a coluna inteira são
  feitas com `summary` ou em uma célula livre.
- Um resumo com `below` alinha o valor à coluna que resume e o rótulo à primeira
  coluna da tabela.
- `count` conta células preenchidas de qualquer tipo (`COUNTA`).
