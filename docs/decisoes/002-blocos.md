# 002. Blocos

Uma aba é montada com blocos (`text`, `table` e `summary`) em vez de células soltas. Cada
um tem posição fixa (`at`) ou fica abaixo de outro (`below`).

O motivo é a API. As fórmulas de uma tabela citam colunas pelo nome, como
`{qtd} * {preco}`, e assim um sistema pode trocar as 10 linhas de um modelo por 10 mil sem
recalcular nenhum endereço. Os totais descem junto.

Em troca, uma fórmula de tabela só enxerga a própria linha. Contas sobre a coluna inteira
são feitas com `summary` ou em uma célula livre.

Dois detalhes do `summary`: o valor sai alinhado à coluna que ele resume, com o rótulo na
primeira coluna da tabela, e `count` conta células preenchidas de qualquer tipo (é o
`COUNTA`, e não o `COUNT`).

Só com blocos o aplicativo ficou incômodo de usar, e a [decisão 008](008-celulas-livres.md)
acrescentou as células livres.
