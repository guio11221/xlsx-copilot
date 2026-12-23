# 015. Conversão de outros formatos

**Decisão.** O motor converte `.xls`, `.xlsb`, `.xlsm`, CSV, texto separado e tabelas
HTML em `.xlsx`, com leitura própria dos formatos binários. A conversão é a mesma no
aplicativo, na API e na linha de comando: `convertToXlsx`, no pacote `converter`.

**Por quê.** Converter no Excel é abrir um arquivo de cada vez, sem saber o que mudou.
Aqui se convertem vários de uma vez, e cada um traz um relatório: todas as fórmulas são
recalculadas e comparadas com os resultados gravados no original.

## Como funciona

```
.xls  ─ xls/  ─┐
.xlsb ─ xlsb/ ─┼→ RawWorkbook → SheetTranslator → WorkbookSpec → writer
.xlsx ─ xml   ─┘                                       ↑
CSV e HTML ─ text-file/ ───────────────────────────────┘
```

- **O conteúdo diz o formato, e não a extensão.** Muitos sistemas gravam uma página HTML
  ou um CSV com o nome `.xls`.
- Os formatos do Excel se encontram em `RawWorkbook`. Dali em diante, estilos, datas,
  mesclas e avisos são um código só.
- `binary/formula.ts` escreve como texto as fórmulas binárias. O `.xls` e o `.xlsb` usam
  a mesma notação, com tamanhos diferentes (`FormulaFormat`).

## Regras

- **O original nunca é alterado**, e nenhum arquivo é substituído: se já houver
  `Vendas.xlsx`, o novo é `Vendas (2).xlsx`.
- **O texto não é estragado.** `00123` e números com mais de 15 dígitos continuam texto,
  e `1-2` não vira data. O Excel muda os três ao abrir um CSV.
- **Decimais e datas são decididos pelo arquivo inteiro.** `1.234` só é ambíguo sozinho.
  Sem prova, vale o costume brasileiro, ou o americano se a vírgula separar os valores.
- **Um nome definido é trocado pelo que ele vale**, porque o nosso documento não tem
  nomes. Só entram os de endereço fixo (`$B$1`).
- **Uma referência circular é aberta em uma célula só**, que fica com o valor gravado. As
  outras fórmulas do círculo continuam.
- No aplicativo, cada conversão roda em um worker, sem acesso ao disco. Na API, nas
  threads que já geram os arquivos.

## Limites conhecidos

- Não abre arquivos com senha, do Excel 95 ou anterior, nem Planilha XML 2003.
- Gráficos de `.xls` não são lidos. Os de `.xlsb` são, porque lá eles são XML.
- Uma fórmula que o nosso motor não calcula vira o valor gravado, mesmo que o Excel
  a calcule.
- Valem também os limites da [decisão 009](009-abrir-xlsx.md).
- O `.xlsb` foi conferido com arquivos montados nos testes, que o LibreOffice também
  abre. Falta conferir com arquivos salvos pelo próprio Excel.
