# 003. Motor de fórmulas próprio, com lista fechada

**Decisão.** O `core` interpreta e calcula as fórmulas. A lista de
funções está em `packages/core/src/formula/functions.ts`, com o nome em
português e a descrição de cada uma.

**Por quê.**

- A prévia da IDE precisa dos resultados, e alguns programas não recalculam
  ao abrir o arquivo.
- Funções como `WEBSERVICE` poderiam enviar dados para fora.
- O HyperFormula é mais completo, mas a licença é GPLv3 ou comercial.

**Consequências.** Em caso de divergência vale o Excel, que recalcula tudo ao
abrir. O arquivo guarda os nomes em inglês; o aplicativo os traduz.

## Onde fica cada coisa

- `functions.ts`: nome, argumentos e ajuda de cada função.
- `evaluate.ts`: percorre a fórmula e entrega os argumentos já calculados.
- `aggregate`, `conditional`, `statistics`, `lookup`, `date-functions` e
  `text-functions`: as contas, sem saber como a fórmula foi escrita.
- `range-view.ts`: como uma função enxerga um intervalo. Só percorre as células
  preenchidas, para `A1:A1048576` não custar um milhão de leituras.

## Regras das funções

- Só aceitamos escrever o que o Excel abre. `COUNTIF(5;">1")` ou um critério sem
  o seu par são recusados, porque fariam o Excel "reparar" o arquivo.
- Funções posteriores ao formato, como `XLOOKUP`, levam `_xlfn.` no arquivo
  (`isNew`). A marca só existe no `writer` e no `reader`.
- A busca exata cria um índice na segunda vez que usa a mesma lista. Sem ele,
  uma coluna com milhares de `VLOOKUP` levaria minutos.
- `TODAY` usa o dia do computador no momento do cálculo. As fórmulas que dependem
  dela são marcadas com `isDaily`, para a leitura de um arquivo não acusar
  diferença com o resultado antigo.
- Em um critério, `31/12/2025` é lido como dia/mês/ano.

## O que falta

- `TEXT` e `VALUE` dependem do idioma do computador (`dd/mm/aaaa` ou
  `dd/mm/yyyy`), e o mesmo arquivo pode dar resultados diferentes.
- `NOW` e as funções de hora esperam o aplicativo mostrar horas.
- Contas com intervalos inteiros, como `SUMPRODUCT((A1:A9="x")*B1:B9)`, e
  resultados que se espalham por várias células.

Comparado com o LibreOffice em cerca de 230 fórmulas, o motor só difere no nome
de alguns erros e em casos raros, nos quais segue o comportamento documentado do
Excel. Exemplos: `0^0` é `#NUM!`, `SUM` ignora valores lógicos vindos de células, e
`DATE(126;1;1)` é 2026.
