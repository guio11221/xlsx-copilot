# 009. Abrir planilhas existentes

O pacote `reader` traduz um arquivo para o nosso documento, só com células livres, e
devolve junto a lista do que não coube (`losses`). O aplicativo mostra essa lista ao abrir.

O nosso formato guarda menos do que o Excel, e alguma perda é inevitável. O que não pode
acontecer é ela passar sem aviso. Foi por isso que escrevemos o leitor: as bibliotecas prontas
descartam partes do arquivo sem dizer quais.

A planilha abre como um documento novo, a não ser que o próprio aplicativo a tenha salvo
([decisão 006](006-aplicativo.md)). Salvar pergunta onde gravar e sugere "Nome (editado).xlsx", para o original não ser trocado por uma versão com menos coisas.

As fórmulas que o motor conhece são refeitas e comparadas com o resultado gravado; as
diferenças entram na lista. As que ele não conhece viram o último valor. Se faltar uma
parte do arquivo, ele não abre, porque abrir o resto esconderia a perda.

O resultado passa pelo mesmo `parseSpec` de qualquer documento. A leitura roda em um
processo à parte da tela (`project/open-worker.ts`), que pode ser cancelado, com limites de 50 MB por arquivo, 400 MB depois de descompactado e
300 mil células.

## Limites

- Referências a outros arquivos, ou a várias abas de uma vez (`Jan:Mar!A1`), viram valores
  fixos.
- Imagens não vêm. Da formatação condicional e das validações, vem o que a [decisão
  018](018-regras.md) descreve.
- Os gráficos vêm com os dados, as cores e os títulos. A [decisão 012](012-graficos.md) diz o
  que falta.
- Uma área mesclada é separada se estiver sobre outra ou for grande demais. Conteúdo
  escondido embaixo de uma mesclagem não vem, com aviso.
- Só vêm os filtros que uma lista de valores refaz ([decisão 017](017-filtro.md)).
- Só vêm as alturas de linha escolhidas à mão. As automáticas são refeitas.
- Arquivos com senha não abrem.

Os códigos de formato são tratados na [decisão 016](016-formatos.md), e os outros tipos de
arquivo, na [015](015-conversao.md).
