# 001. Um documento só para o aplicativo e a API

O aplicativo e a API produzem o mesmo documento, o WorkbookSpec, e chamam a mesma função,
`compileWorkbook`. Com dois caminhos de geração, mais cedo ou mais tarde um aceitaria o
que o outro recusa.

O código foi dividido em pacotes, cada um com um limite claro:

| Pacote | Faz | Não pode |
|---|---|---|
| `spec` | Define e confere a forma do documento | Ter regra de negócio |
| `core` | Confere o significado, calcula e transforma em células | Conhecer HTTP, tela ou o arquivo xlsx |
| `writer` | Grava as células em xlsx | Validar ou decidir regras |
| `reader` | Traduz arquivos existentes para o documento | Acessar o disco |
| `converter` | Lê, calcula e grava, com o relatório | Ter regra própria de algum formato |
| `zip` | Grava e lê o ZIP que embrulha o xlsx | Conhecer planilhas |

As dependências vão em um sentido só, `apps → converter → writer e reader → core → spec`. O npm
deixaria qualquer pacote importar qualquer outro, então quem garante isso é o
`eslint.config.js`.

Os pacotes rodam também na tela do aplicativo e por isso não podem usar módulos do Node.
São consumidos direto do `.ts`, sem build.
