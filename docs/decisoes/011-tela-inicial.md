# 011. Abertura, tela inicial e ferramentas de dados

**Decisão.** O aplicativo abre com uma janela curta de abertura e cai em uma tela
inicial, com modelos e arquivos recentes. A mesma tela é a guia Arquivo.

**Por quê.** Abrir direto em uma planilha vazia escondia o que o aplicativo faz e
obrigava a procurar o arquivo de ontem de novo.

## Abertura

- É uma janela à parte (`electron/splash.ts`), enquanto a principal carrega
  escondida. Fica 1,5 segundo, o tempo da animação. Se a principal não ficar
  pronta em 10 segundos, ela aparece assim mesmo.
- `splash.html` não tem nenhum script. Com a redução de movimento ligada no
  Windows, não há animação.

## Tela inicial

- Cobre o editor, que continua montado por baixo. Voltar não perde nada, e enquanto
  isso o editor fica `inert`, sem receber teclado nem mouse.
- **Os modelos são documentos comuns** (`start/templates.ts`), e a miniatura é
  desenhada pela mesma grade do editor. Assim ela nunca mostra outra coisa. Os
  testes conferem que nenhum tem erro.
- **Os recentes ficam no processo principal** (`electron/recent.ts`), em
  `recentes.json`, na pasta de dados do aplicativo. A lista não confere se cada
  arquivo existe, porque uma pasta de rede fora do ar travaria a tela.

## Ferramentas

- **Classificar com uma só coluna selecionada usa a região toda.** O Excel pergunta;
  mexer só na coluna separaria cada valor do resto da linha.
- A primeira linha é tratada como título quando só tem textos e a de baixo tem outro
  tipo de valor, ou quando só ela está em negrito.
- **Substituir age no que se edita**, inclusive em fórmulas, e nunca no resultado
  delas. Se uma fórmula ficasse com erro, nada é trocado.
- O pincel leva estilo e formato de número. Em uma tabela leva só o estilo, porque o
  formato é da coluna.

## Limites conhecidos

- A lista de letras é fixa. Uma que o computador não tenha aparece como Calibri.
- Classificar usa uma coluna por vez.
