# 004. Gravação e ZIP próprios

**Decisão.** O `writer` escreve o XML do xlsx, e o pacote `zip` grava e lê o arquivo
que o embrulha. Nenhuma biblioteca de terceiros participa.

**Por quê.** Até a versão 0.8 usávamos o ExcelJS e o JSZip. O ExcelJS é lento, quase
não recebe manutenção, não grava gráficos e trazia falhas conhecidas nas
dependências dele. Com 200 mil células, a gravação própria leva cerca de um terço do
tempo e da memória.

## Onde fica cada coisa

- `packages/zip`: o formato ZIP. Não conhece planilhas.
- `writer/package.ts`: as partes do arquivo, os tipos e as ligações entre elas.
- `writer/worksheet.ts`: uma aba, gerada linha por linha.
- `writer/styles.ts` e `shared-strings.ts`: as listas de estilos e de textos, que as
  células citam pelo número.
- `writer/charts.ts` e `chart-xml.ts`: gráficos.

## Regras

- **A compressão é a que já vem no Node e no Chromium** (`CompressionStream`). O
  formato ao redor dela é nosso.
- **A ordem dos elementos no XML é a do formato.** Fora dela, o Excel diz que o
  arquivo está corrompido. Os testes conferem a ordem e se toda parte está declarada
  e ligada.
- **O mesmo documento gera sempre os mesmos bytes.** A data dentro do ZIP é fixa.
- **Ao ler, o tamanho declarado é um limite.** Um arquivo que abra maior do que diz
  é recusado no meio, sem encher a memória, e a soma de conferência é verificada.
- Os testes do `writer` conferem o XML gravado, e não o que o nosso `reader` entende:
  um erro igual nos dois passaria despercebido.

## Limites conhecidos

- Os arquivos gravados não passam de 4 GB. Os lidos podem usar os campos de 64 bits.
- O arquivo não leva autor, data nem tema de cores.
