# 013. Conferência do documento

A forma do documento é descrita com peças nossas, em `spec/shape.ts`. De uma descrição só
saem a conferência, os tipos do TypeScript e o JSON Schema.

Até a versão 0.8 usávamos o Zod, do qual precisávamos de uma parte pequena. Com o nosso, as
mensagens dizem o que era esperado e o que veio, e o aplicativo deixou de tentar gerar
código ao abrir. Conferir 200 mil linhas passou de cerca de 190 ms para 40 ms.

A conferência nunca lança exceção: junta todos os problemas, cada um com o caminho do
campo, e devolve uma cópia só com o que foi descrito. O objeto recebido não é alterado.

Alguns casos merecem explicação:

- Um campo desconhecido é um problema. Ignorado, um erro de digitação viraria uma planilha
  errada.
- Quando há várias formas possíveis, o campo `type` escolhe uma, e só aparecem os erros
  dela.
- Uma lista acima do limite não é percorrida, porque pode ser enorme.
- `__proto__` é recusado como nome, porque alteraria o objeto em vez de criar um campo.
