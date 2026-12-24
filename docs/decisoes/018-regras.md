# 018. Formatação condicional e validação

As duas são listas de regras da aba (`conditionalFormats` e `validations`), cada uma com um
intervalo e, se preciso, fórmulas. Elas usam o mesmo motor das células, então aceitam as
mesmas funções e passam pelas mesmas conferências.

Uma fórmula de regra vale para a primeira célula do intervalo e se desloca nas outras,
como no `.xlsx`. Por isso o arquivo recebe a fórmula como ela está, e nós só fazemos o
deslocamento para mostrar a planilha na tela (`compile/rules.ts`). Essa conta só acontece quando
alguém pede, porque a API e a gravação não precisam dela.

Ao inserir e excluir linhas, o intervalo e as fórmulas acompanham (`document/rules.ts`). Se a
linha excluída for a primeira da regra, as fórmulas passam a valer para a que sobrou.

As validações não podem se sobrepor: o Excel recusa arquivos assim, e não haveria como saber qual vale.
Na formatação condicional isso é normal, e a regra de cima tem preferência.

Um valor recusado é conferido no documento já editado, antes de a edição valer. Assim a
regra pode depender da própria célula, como em `COUNTIF(A$1:A$9,A1)=1`.

## Limites

- Conjuntos de ícones e regras por desvio padrão não existem aqui, e não vêm de outros
  arquivos. De `.xls` e `.xlsb`, nenhuma regra vem.
- Barras de dados partem do zero e não mostram negativos. Escalas vão do menor ao maior
  valor, com a mediana no meio. Regras diferentes disso são simplificadas, com aviso.
- Bordas e formatos de número de uma regra não são trazidos.
- Copiar e colar células não leva as regras, e colar valores não passa pela validação. *Próximo
  inválido* acha o que ficou errado.
- Um intervalo com mais de 20 mil células só é percorrido até onde a aba tem conteúdo.
