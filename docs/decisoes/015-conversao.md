# 015. Conversão de outros formatos

O pacote `converter` transforma `.xls`, `.xlsb`, `.xlsm`, CSV, texto separado e tabelas HTML
em `.xlsx`. O aplicativo, a API e a linha de comando chamam a mesma função, `convertToXlsx`.

No Excel, converter é abrir um arquivo de cada vez e salvar como outro tipo, sem saber o que
mudou. Aqui vão vários de uma vez, e as fórmulas de cada um são recalculadas e comparadas
com os resultados gravados no original.

## Caminho

```
.xls  ─ xls/  ─┐
.xlsb ─ xlsb/ ─┼→ RawWorkbook → SheetTranslator → WorkbookSpec → writer
.xlsx ─ xml   ─┘                                       ↑
CSV e HTML ─ text-file/ ───────────────────────────────┘
```

Os formatos do Excel se encontram em `RawWorkbook`, e dali em diante estilos, datas, mesclas
e avisos são um código só. `binary/formula.ts` escreve como texto as fórmulas binárias; o
`.xls` e o `.xlsb` usam a mesma notação, com tamanhos diferentes (`FormulaFormat`).

O formato é decidido pelo conteúdo. Muitos sistemas gravam uma página HTML ou um CSV com o
nome `.xls`.

## Regras

O original nunca é alterado e nenhum arquivo é substituído. Se já houver `Vendas.xlsx`, o
novo é `Vendas (2).xlsx`.

Em um CSV, `00123` e números com mais de 15 dígitos continuam texto, e `1-2` não vira data.
O Excel muda os três ao abrir. O separador decimal e a ordem das datas são decididos olhando
o arquivo inteiro, porque `1.234` só é ambíguo sozinho. Sem nenhuma pista, vale o costume
brasileiro, ou o americano se a vírgula separar os valores.

Nomes definidos são trocados pelo que valem, já que o nosso documento não tem nomes. Só
entram os de endereço fixo (`$B$1`).

Uma referência circular é aberta em uma célula, que fica com o valor gravado. As outras
fórmulas do círculo continuam vivas.

No aplicativo, cada conversão roda em um worker, sem acesso ao disco. Na API, nas threads
que já geram os arquivos.

## Limites

- Arquivos com senha, do Excel 95 ou anterior e Planilha XML 2003 não abrem.
- Os gráficos de `.xls` não são lidos. Os de `.xlsb` são, porque lá eles são XML.
- Uma fórmula que o nosso motor não calcula vira o valor gravado, mesmo que o Excel a
  calcule.
- Valem também os limites da [decisão 009](009-abrir-xlsx.md).

O `.xlsb` foi conferido com arquivos montados nos testes, que o LibreOffice também abre.
Falta conferir com arquivos salvos pelo próprio Excel.
