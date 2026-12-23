# 013. Validador próprio

**Decisão.** A forma do documento é descrita com peças nossas, em `spec/shape.ts`. De
uma só descrição saem a conferência, os tipos do TypeScript e o JSON Schema.

**Por quê.** Até a versão 0.8 usávamos o Zod, do qual precisávamos de uma parte
pequena. Com o nosso, as mensagens dizem o que era esperado e o que veio, e o
aplicativo deixou de tentar gerar código ao abrir. Conferir 200 mil linhas passou de
cerca de 190 ms para 40 ms.

## Regras

- **Nunca lança exceção.** Junta todos os problemas, cada um com o caminho do campo.
- **Devolve uma cópia** só com o que foi descrito, sem alterar o que recebeu.
- **Um campo desconhecido é um problema**, apontado no próprio campo. Um erro de
  digitação ignorado viraria uma planilha errada.
- **O campo `type` escolhe a forma** entre várias, para só aparecerem os erros dela.
- **Uma lista acima do limite não é percorrida**, porque pode ser enorme.
- **`__proto__` é recusado como nome**, porque alteraria o objeto em vez de criar um
  campo.
