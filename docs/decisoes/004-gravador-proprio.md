# 004. Gravação do .xlsx e ZIP

O `writer` escreve o XML do arquivo e o pacote `zip` o embrulha. Até a versão 0.8 usávamos
o ExcelJS e o JSZip. O ExcelJS é lento, quase não recebe manutenção, não grava gráficos e
trazia falhas conhecidas nas dependências dele. Com 200 mil células, a gravação própria
leva cerca de um terço do tempo e da memória.

No `writer`, `package.ts` cuida das partes do arquivo e das ligações entre elas,
`worksheet.ts` gera uma aba linha por linha, e `styles.ts` e `shared-strings.ts` guardam as
listas de estilos e textos que as células citam pelo número. Os gráficos estão em
`charts.ts` e `chart-xml.ts`.

A compressão é a que já vem no Node e no Chromium (`CompressionStream`). O formato ao
redor dela é nosso.

## Cuidados

A ordem dos elementos no XML é obrigatória. Fora dela, o Excel diz que o arquivo está
corrompido, sem explicar onde. Os testes conferem a ordem e se toda parte está declarada e
ligada.

Os testes do `writer` olham o XML gravado, e não o que o `reader` entende dele. Um mesmo
erro nos dois lados passaria despercebido.

O mesmo documento gera sempre os mesmos bytes, porque a data dentro do ZIP é fixa.

Na leitura, o tamanho que o ZIP declara é tratado como limite. Um arquivo que se expanda
além dele é recusado no meio, antes de encher a memória.

## Limites

Os arquivos gravados não passam de 4 GB e não levam autor, data nem tema de cores.
