# Guia do aplicativo

Quem usa o Excel já conhece quase tudo: a faixa de opções, a barra de fórmulas e os
atalhos são os mesmos. Este guia trata do que funciona de outro jeito.

![Tela inicial, com modelos e arquivos recentes](imagens/inicio.png)

## Salvar e abrir

*Salvar* (Ctrl+S) grava um `.xlsx`, que abre no Excel. As tabelas, os totais e os tipos das
colunas vão guardados dentro dele, e ao reabrir no aplicativo tudo volta como estava. Se
o arquivo for alterado em outro programa, valem as mudanças de lá, e as tabelas passam a ser
células comuns.

Dá para salvar mesmo com problemas apontados. No Excel, o que eles afetam pode aparecer
incompleto até a correção.

*Exportar uma cópia* (Ctrl+E) grava outro arquivo sem mudar o que está aberto: um `.xlsx`
sem esses dados guardados, para enviar a alguém, ou o modelo em `.json` que a
[API](api.md) recebe.

Um arquivo feito em outro programa abre como cópia. O primeiro Salvar pergunta onde gravar
e sugere outro nome, para o original não ser substituído sem querer. Se algo não puder ser
trazido, uma lista aparece logo na abertura. Os projetos `.json` de versões anteriores
também abrem, e passam a ser salvos em `.xlsx`.

Se houver mudanças por salvar, o aplicativo pergunta antes de sair, de abrir outro arquivo
ou de começar uma planilha nova. Arquivos grandes mostram o andamento da leitura, que pode
ser cancelada; a planilha atual só sai da tela quando a outra estiver pronta. Também dá
para abrir um arquivo soltando-o sobre a janela.

## Achar uma ferramenta

Alt+Q leva ao campo *Pesquisar ferramentas*, no alto da janela. Escreva o que quer fazer,
como "congelar" ou "tirar espaços", e use Enter. A lista mostra em que guia cada comando
fica, ou o atalho dele.

Ctrl+F1, ou um duplo clique no nome de uma guia, recolhe a faixa de opções.

## Tabelas

Selecione os dados e use Ctrl+T, ou *Inserir › Tabela*. Em uma tabela:

- digitar na linha de baixo cria uma linha, e digitar ao lado dos títulos cria uma coluna;
- uma fórmula vale para a coluna inteira;
- cada coluna tem um tipo, e um valor que não combina com ele é apontado como problema;
- *Linha de totais*, na guia Tabela, soma as colunas em que isso faz sentido.

Enquanto houver problemas, não dá para exportar uma cópia. Clique em um deles, na lista, para
ir até a célula.

No `.xlsx` exportado, a tabela sai como células comuns com fórmulas, e não como uma
"Tabela" do Excel.

## Filtrar e classificar

Ctrl+Shift+L põe um botão em cada título da lista. Nele se escolhem os valores que devem
aparecer. Para ir direto, selecione uma célula e use *Dados › Filtrar pelo valor*.

Com um filtro ligado, copiar, preencher, apagar e formatar valem só para as linhas à vista.
Classificar move a lista toda. Se uma edição fizer a linha deixar de atender ao filtro, ela
some na hora, com um aviso no rodapé. No Excel, seria preciso reaplicar o filtro.

*Dados › Classificar…* ordena por até cinco colunas.

## Arrumar textos

Na guia Dados:

- *Dividir texto* separa "Silva; João" em colunas e mostra antes como vai ficar;
- *Texto em número* converte números que vieram como texto, como `1.234,50`;
- *Maiúsculas*, *Minúsculas*, *Nomes Próprios* e *Tirar espaços* mudam o texto na própria
  célula, sem fórmula. O que já é fórmula, número ou data fica como está.

## Destacar células

*Página Inicial › Condicional* muda a aparência das células conforme o valor: acima de um
número, com um texto, repetidas, entre as maiores, ou onde uma fórmula der VERDADEIRO. Também
há escalas de cores e barras de dados. *Gerenciar as regras* mostra todas, na ordem em que
valem.

Para destacar a linha inteira, selecione a lista toda e use uma fórmula com a coluna fixa,
como `=$D2="Atrasado"`.

## Controlar o que pode ser digitado

*Dados › Validação de dados* limita as células a uma lista de opções, a números, datas ou horas
em uma faixa, a um tamanho de texto ou a uma fórmula. Uma célula com lista ganha um botão ao
lado; Alt+↓ também a abre. As opções podem ser escritas ali ou vir de um intervalo, como
`=Listas!A2:A20`.

A validação vale para o que é digitado. *Próximo inválido* acha o que já estava na planilha
ou foi colado.

## Atingir meta

*Dados › Atingir meta* responde perguntas como "quanto preciso vender para sobrar 5.000?". Diga
a célula com a fórmula, o resultado desejado e a célula que pode mudar. O valor encontrado
aparece antes de ser usado.

## Fórmulas

As funções são escritas em português, com ponto e vírgula: `=SOMASE(A1:A9;"Sul";B1:B9)`.
A [lista completa](funcoes.md) tem todas as que o aplicativo calcula.

Uma fórmula pode ler outra aba (`=Taxas!B1`). Dentro de uma tabela, ela só usa colunas
da própria linha.

Para conferir uma planilha, a guia Fórmulas tem *Mostrar fórmulas*, que as escreve nas
células, *Células de origem*, que destaca o que a fórmula selecionada usa, e *Próximo erro*.

## Datas e horas

`23/12/2026`, `14:30`, `2:30 PM` e `23/12/2026 14:30` são reconhecidos ao digitar.

Somas e diferenças de horas novas usam o formato `[h]:mm`, que passa de 24. No formato
comum, `hh:mm`, um total de 25 horas apareceria como 01:00.

## Formatos de número

A lista da guia Página Inicial tem os mais usados. Para os outros, Ctrl+1 abre um painel
com códigos prontos, prévia e um campo para escrever o seu:

| Código | Mostra |
|---|---|
| `#.##0,00` | 1.234,50 |
| `0,0" kg"` | 12,5 kg |
| `#.##0,00;[Vermelho]-#.##0,00` | negativos em vermelho |
| `dd/mm/aaaa` | 23/12/2026 |
| `mmm/aa` | dez/26 |
| `[h]:mm` | 35:00 |

Textos vão entre aspas. `R$` é a exceção e pode ficar sem.

Na função `TEXTO`, use `aaaa` para o ano. Com `yyyy`, o resultado é a palavra "yyyy", e
seria assim também no Excel em português.

## Gráficos

Selecione os dados e escolha o tipo em *Inserir*. Há colunas, barras, linhas, área, pizza,
rosca e dispersão. No arquivo exportado são gráficos do Excel, que podem ser editados lá.

## Converter arquivos

*Arquivo › Converter* aceita `.xls` (Excel 97 a 2003), `.xlsb`, `.xlsm`, `.csv`, texto
separado e páginas HTML com tabelas. O formato é reconhecido pelo conteúdo, então um
"xls" que na verdade é HTML, comum em relatórios de sistemas, também abre.

O novo arquivo fica na mesma pasta. Se já existir um com o nome, o aplicativo cria
`Vendas (2).xlsx`.

Em um CSV, códigos como `00123` e números com mais de 15 dígitos continuam como texto, e
`1-2` não vira data.

Leia as diferenças antes de apagar o original. Uma fórmula "com resultado diferente"
merece ser aberta e conferida. A conversão foi testada com arquivos do LibreOffice e com
arquivos montados para os testes; ainda não com um conjunto grande de planilhas do Excel.

## O que ainda não vem de outros arquivos

- Imagens, macros, tabelas dinâmicas, comentários e links
- Regras de formatação com ícones ou por desvio padrão. As outras, e as validações, vêm de
  `.xlsx` e `.xlsm`, mas não de `.xls` e `.xlsb`
- Gráficos de `.xls`, e os de radar, bolhas, ações e superfície
- Filtros por cor, por condição ("maior que") ou pelos dez maiores, quando a lista de valores
  não basta para refazê-los. As linhas que eles escondiam continuam ocultas
- Abas ocultas: elas vêm, mas aparecem

Arquivos com senha e os do Excel 95 ou anterior não abrem. O limite é de 50 MB e
300 mil células por arquivo aberto.

## Atalhos

Os de copiar, colar, desfazer, negrito e localizar são os de sempre. Estes também existem:

| Atalho | Faz |
|---|---|
| F2 | Edita a célula |
| F4 | Na fórmula, alterna `A1`, `$A$1`, `A$1` e `$A1` |
| Alt+Enter | Quebra a linha dentro da célula |
| Ctrl+Enter | Escreve o mesmo em toda a seleção |
| Ctrl+D, Ctrl+R | Repete a primeira linha ou coluna da seleção |
| Ctrl+T | Cria uma tabela |
| Ctrl+1 | Abre os formatos de número |
| Ctrl+Shift+V | Cola só os valores |
| Ctrl+Shift+L | Liga ou desliga o filtro |
| Ctrl+9, Ctrl+0 | Oculta as linhas ou as colunas da seleção |
| Ctrl+Shift+9 | Reexibe as linhas ocultas dentro da seleção ou ao lado dela |
| Ctrl+;, Ctrl+Shift+; | Escreve a data de hoje ou a hora atual |
| Alt+= | Soma automática |
| Alt+↓ | Abre a lista de opções da célula |
| Ctrl++, Ctrl+- | Insere ou exclui linhas. Com colunas inteiras selecionadas, age nelas |
| Ctrl+Espaço, Shift+Espaço | Seleciona a coluna ou a linha |
| Ctrl+A | Seleciona os dados em volta |
| Ctrl+PgUp, Ctrl+PgDn | Troca de aba |
| Ctrl+H | Substitui |
| Ctrl+G | Vai até um endereço |
| Alt+Q | Pesquisa uma ferramenta |
| Ctrl+F1 | Recolhe a faixa de opções |
| F11 | Tela cheia |
| Ctrl+E | Exporta uma cópia |
