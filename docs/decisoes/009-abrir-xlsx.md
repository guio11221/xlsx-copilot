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

## Leitura própria

O leitor percorre o XML direto e só entende o que o nosso documento guarda. As
bibliotecas prontas perdem partes do arquivo sem dizer o que ignoraram. O ZIP é
aberto pelo pacote `zip` ([decisão 004](004-gravador-proprio.md)).

## Segurança

A leitura roda na tela, que é isolada do disco. Há limites de 50 MB por arquivo,
400 MB depois de descompactado e 300 mil células.

## Formatos de número

Todo código de formato é mantido ([decisão 016](016-formatos.md)). Ele só vira um dos
nossos formatos simples se mostrar tudo do mesmo jeito.

## Limites conhecidos

- Referências a outros arquivos, ou a várias abas de uma vez (`Jan:Mar!A1`),
  viram valores fixos.
- Imagens, filtros, validações e formatação condicional não vêm.
- Gráficos vêm com os dados, as cores e os títulos. O que não vem está na
  [decisão 012](012-graficos.md).
- Uma área mesclada só é separada se estiver sobre outra ou for grande demais. O
  conteúdo que o arquivo guardar escondido sob uma mesclagem é avisado e não vem.
- Só vêm as alturas de linha escolhidas à mão. As automáticas são refeitas.
- Não abre arquivos com senha. Os outros formatos estão na [decisão 015](015-conversao.md).
