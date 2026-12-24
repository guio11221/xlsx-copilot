# 011. Tela inicial e ferramentas de dados

O aplicativo mostra uma abertura curta e cai em uma tela com modelos e arquivos recentes,
que é também a guia Arquivo. Antes ele abria direto em uma planilha vazia, e era preciso
procurar de novo o arquivo de ontem.

## Abertura

É uma janela à parte (`electron/splash.ts`), que aparece enquanto a principal carrega
escondida. Fica no mínimo 2,3 segundos, o tempo da animação. Se a principal não ficar pronta em
10 segundos, ela aparece assim mesmo.

`splash.html` não tem nenhum script. A barra de andamento acompanha o carregamento de verdade: o
processo principal muda uma variável de estilo da página a cada etapa. As colunas em 3D também
são só CSS. Com a redução de movimento ligada no Windows, não há
animação.

## Tela inicial

Ela cobre o editor, que continua montado por baixo. Voltar não perde nada, e enquanto isso
o editor fica `inert`, sem receber teclado nem mouse.

Os modelos são documentos comuns (`start/templates.ts`), e a miniatura é desenhada pela
mesma grade do editor, então ela não tem como mostrar outra coisa. Os testes conferem que
nenhum modelo tem erro.

Os recentes ficam em `recentes.json`, na pasta de dados do aplicativo, e são controlados
pelo processo principal (`electron/recent.ts`). A lista não confere se cada arquivo existe:
uma pasta de rede fora do ar travaria a tela.

## Classificar, substituir e pincel

Com uma coluna só selecionada, classificar usa a região toda. O Excel pergunta o que fazer;
mexer só na coluna separaria cada valor do resto da linha. A primeira linha é tratada como
título quando só tem textos e a de baixo tem outro tipo de valor, ou quando só ela está em
negrito.

Substituir age no que se edita, inclusive em fórmulas, e nunca no resultado delas. Se uma
fórmula ficasse com erro, nada é trocado.

O pincel leva estilo e formato de número. Em uma tabela leva só o estilo, porque o formato
é da coluna.

## Limites

- A lista de letras é fixa. Uma que o computador não tenha aparece como Calibri.
