# xlsx-copilot

Editor de planilhas para Windows que grava `.xlsx`, converte arquivos antigos e tem
uma API para gerar planilhas a partir de outros sistemas.

![Uma planilha de fluxo de caixa aberta no aplicativo](docs/imagens/editor.png)

## Instalar

Baixe o instalador na [página de versões](https://github.com/guio11221/xlsx-copilot/releases/latest).
Funciona no Windows de 64 bits e não pede senha de administrador.

O instalador ainda não é assinado. Se o Windows mostrar "O Windows protegeu o
computador", clique em *Mais informações* e depois em *Executar assim mesmo*.

O [guia do aplicativo](docs/aplicativo.md) mostra o que dá para fazer e o que ainda
falta.

## Converter planilhas

Em *Arquivo › Converter*, escolha quantos arquivos quiser: `.xls`, `.xlsb`, `.xlsm`,
`.csv`, texto separado ou tabelas em HTML. Cada um vira um `.xlsx` na mesma pasta, e o
original fica como estava.

![Quatro arquivos convertidos, dois deles com diferenças listadas](docs/imagens/converter.png)

As fórmulas são recalculadas e comparadas com os resultados que estavam no arquivo. O
que mudou ou ficou de fora aparece embaixo de cada nome, com as células.

Para uma pasta inteira, a partir do código:

```sh
npm run converter -- C:\Planilhas --saida C:\Convertidas
```

## Gerar planilhas por código

A API recebe um JSON e devolve o arquivo pronto. Este documento cria uma tabela com
uma coluna calculada e uma linha de total:

```json
{
  "version": 1,
  "sheets": [{
    "name": "Vendas",
    "blocks": [
      { "id": "vendas", "type": "table", "at": "A1",
        "columns": [
          { "key": "produto", "header": "Produto", "type": "text" },
          { "key": "qtd", "header": "Qtd", "type": "number" },
          { "key": "preco", "header": "Preço", "type": "currency", "currency": "BRL" },
          { "key": "total", "header": "Total", "type": "formula", "formula": "{qtd} * {preco}",
            "format": { "type": "currency", "currency": "BRL" } }
        ],
        "rows": [
          { "produto": "Caneta", "qtd": 10, "preco": 2.5 },
          { "produto": "Caderno", "qtd": 12, "preco": 18.9 }
        ] },
      { "id": "soma", "type": "summary", "below": "vendas", "column": "total", "fn": "sum", "label": "Total" }
    ]
  }]
}
```

Os projetos salvos pelo aplicativo usam esse mesmo formato. Dá para montar o modelo na
tela, com cores e gráficos, e deixar seu sistema trocar só as linhas.

Veja [como usar a API](docs/api.md) e [os campos do documento](docs/documento.md).

## Rodar a partir do código

Precisa do Node 24 ou mais novo.

```sh
npm install
npx install-electron
npm start
```

O segundo comando baixa o Electron e só é necessário na primeira vez. Os outros
comandos e a organização do código estão no [guia de desenvolvimento](docs/desenvolvimento.md).

## Documentação

- [Guia do aplicativo](docs/aplicativo.md): edição, tabelas, horas, conversão e atalhos
- [Funções](docs/funcoes.md): todas as fórmulas aceitas, em português e em inglês
- [API](docs/api.md): rotas, erros e configuração
- [Documento](docs/documento.md): o JSON que descreve uma planilha
- [Desenvolvimento](docs/desenvolvimento.md): como o código é dividido e como mexer nele
- [Decisões](docs/decisoes/README.md): o que foi escolhido em cada parte, e o motivo
