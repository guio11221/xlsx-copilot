# 001. Uma spec única e dependências em um só sentido

**Decisão.** A IDE e a API produzem o mesmo documento, o WorkbookSpec, e chamam
a mesma função, `compileWorkbook`. O código é TypeScript em todas as partes.

| Pacote | Faz | Não pode |
|---|---|---|
| `spec` | Define e confere a forma do documento | Ter regra de negócio |
| `core` | Valida o significado, calcula e transforma em células | Conhecer HTTP, tela ou o arquivo xlsx |
| `writer` | Grava as células em xlsx | Validar ou decidir regras |
| `reader` | Traduz um xlsx existente para o documento | Acessar o disco ou calcular |
| `zip` | Grava e lê o arquivo que embrulha o xlsx, para `writer` e `reader` | Conhecer planilhas |

O sentido é `apps → writer e reader → core → spec`, garantido pelo `eslint.config.js`.

**Por quê.** Com dois caminhos de geração, a IDE e a API acabariam aceitando
documentos diferentes.

**Consequências.** Os pacotes rodam também no navegador, então não podem usar
módulos do Node. Eles são consumidos direto do `.ts`, sem etapa de build.
