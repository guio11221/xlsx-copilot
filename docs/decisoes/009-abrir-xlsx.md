# 009. Abrir planilhas existentes

**Decisão.** O pacote `reader` traduz um `.xlsx` para o nosso documento, só com
células livres, e devolve junto a lista do que não coube (`losses`). O
aplicativo mostra essa lista ao abrir.

**Por quê.** O nosso formato guarda menos que o Excel. Perder algo é aceitável;
perder sem avisar, não.

## Regras

- **O arquivo original nunca é alterado em silêncio.** A planilha abre como um
  documento novo: Salvar pergunta onde gravar o projeto, e Exportar sugere
  "Nome (editado).xlsx".
- **Uma fórmula que o motor não calcula vira o último valor gravado.** As que ele
  calcula são refeitas e comparadas com o arquivo; as diferenças são avisadas.
- **Um arquivo com partes faltando não abre.** Abrir o resto esconderia a perda.
- O resultado passa pelo mesmo `parseSpec` de qualquer documento.

## Por que não usar o ExcelJS para ler

O ExcelJS grava bem, mas ao ler perde a fórmula de células com link, falha com
alguns desenhos e tabelas e não diz o que ignorou. O leitor próprio percorre o
XML direto, com o `jszip`, e só entende o que o nosso documento guarda.

## Segurança

A leitura roda na tela, que é isolada do disco. Há limites de 50 MB por arquivo,
400 MB depois de descompactado e 300 mil células.

## Limites conhecidos

- Referências a outros arquivos, ou a várias abas de uma vez (`Jan:Mar!A1`),
  viram valores fixos.
- Horas viram números, em dias.
- Imagens, filtros, validações e formatação condicional não vêm.
- Gráficos vêm com os dados, as cores e os títulos. O que não vem está na
  [decisão 012](012-graficos.md).
- Uma área mesclada só é separada se estiver sobre outra ou for grande demais. O
  conteúdo que o arquivo guardar escondido sob uma mesclagem é avisado e não vem.
- Só vêm as alturas de linha escolhidas à mão. As automáticas são refeitas.
- Não abre `.xls` nem arquivos com senha.
