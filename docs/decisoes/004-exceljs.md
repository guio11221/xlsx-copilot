# 004. ExcelJS, isolado no pacote writer

**Decisão.** O xlsx é gravado com o ExcelJS 4.4, usado só dentro de `writer`.

**Por quê.** Roda no Node e no navegador e cobre o que a primeira versão pede.

**Riscos conhecidos.**

- A manutenção é lenta, e ele não cria gráficos nativos. Quem os grava é o `writer`, depois dele (veja a
  [decisão 012](012-graficos.md)).
- O `npm audit` acusa falhas em `unzipper` (extração de arquivos) e `uuid`. O
  `writer` só grava, e não usa a extração. **Reavaliar antes de importar
  arquivos de usuários.**
- O arquivo é montado inteiro na memória. Com 100 mil linhas e 4 colunas, a
  medição variou de 1 a 2 s para compilar e de 5 a 9 s para gravar, com 1,1 GB
  de memória. A API precisa de um limite de linhas bem menor que o do Excel.
