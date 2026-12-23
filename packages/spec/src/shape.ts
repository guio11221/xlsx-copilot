import type { PathSegment, Problem } from "./problem.ts";
import { formatPath } from "./problem.ts";

/**
 * Peças para descrever a forma de um documento JSON.
 *
 * Cada descrição serve a três coisas, que assim nunca discordam: conferir um
 * valor vindo de fora, gerar o tipo do TypeScript e publicar o JSON Schema.
 */
export interface Shape<Out, In = Out> {
  /** A mesma descrição em JSON Schema. */
  readonly json: JsonSchema;
  /**
   * Confere o valor e devolve uma cópia só com o que foi descrito. Os problemas
   * vão para `checker`; se houver algum, o que é devolvido não vale nada.
   */
  check(value: unknown, checker: Checker): Out;
  /** Só existe nos tipos: o que se pode escrever, antes de preencher os padrões. */
  readonly input?: In;
}

type JsonSchema = Readonly<Record<string, unknown>>;
type AnyShape = Shape<unknown, unknown>;

/** O valor já conferido, com os padrões preenchidos. */
export type Output<S> = S extends Shape<infer Out, infer _In> ? Out : never;
/** O que se pode escrever. */
export type Input<S> = S extends Shape<infer _Out, infer In> ? In : never;

/** Um campo que pode faltar. */
interface Optional<S extends AnyShape> {
  readonly optional: S;
}
/** Um campo que, se faltar, recebe um valor. */
interface Defaulted<S extends AnyShape> {
  readonly defaulted: S;
  /** Cria o valor a cada uso, para dois documentos nunca dividirem a mesma lista. */
  readonly create: () => Output<S>;
}
type Field = AnyShape | Optional<AnyShape> | Defaulted<AnyShape>;
type Fields = Readonly<Record<string, Field>>;

type Flat<T> = { [Key in keyof T]: T[Key] } & {};
type KeysOf<F extends Fields, Kind> = { [Key in keyof F]: F[Key] extends Kind ? Key : never }[keyof F];
type OutputOf<F> = F extends Defaulted<infer S> ? Output<S> : F extends Optional<infer S> ? Output<S> | undefined : Output<F>;
type InputOf<F> = F extends Defaulted<infer S> ? Input<S> | undefined : F extends Optional<infer S> ? Input<S> | undefined : Input<F>;
type ObjectOutput<F extends Fields> = Flat<
  { [Key in Exclude<keyof F, KeysOf<F, Optional<AnyShape>>>]: OutputOf<F[Key]> } & { [Key in KeysOf<F, Optional<AnyShape>>]?: OutputOf<F[Key]> }
>;
type ObjectInput<F extends Fields> = Flat<
  { [Key in KeysOf<F, AnyShape>]: InputOf<F[Key]> } & { [Key in Exclude<keyof F, KeysOf<F, AnyShape>>]?: InputOf<F[Key]> }
>;

/** Percorre um documento guardando onde está e o que encontrou de errado. */
export class Checker {
  readonly problems: Problem[] = [];
  readonly #path: PathSegment[] = [];

  /** Confere uma parte de dentro, anotando o caminho até ela. */
  inside<Out>(segment: PathSegment, shape: Shape<Out, unknown>, value: unknown): Out {
    this.#path.push(segment);
    const result = shape.check(value, this);
    this.#path.pop();
    return result;
  }

  /** @returns `never` só para o tipo: quem chama não usa o valor, porque já há um problema. */
  fail(message: string): never {
    this.problems.push({ code: "SHAPE_INVALID", path: formatPath(this.#path), message });
    return undefined as never;
  }

  mismatch(expected: string, value: unknown): never {
    return this.fail(value === undefined ? `Este campo é obrigatório: esperava ${expected}.` : `Valor inválido: esperava ${expected}, recebeu ${describe(value)}.`);
  }

  /** Aponta o próprio campo, e não o objeto, para a IDE marcar o ponto exato. */
  unknownField(name: string): void {
    this.problems.push({ code: "SHAPE_UNKNOWN_FIELD", path: formatPath([...this.#path, name]), message: `O campo "${name}" não existe aqui.` });
  }
}

function describe(value: unknown): string {
  if (value === null) return "nulo";
  if (Array.isArray(value)) return "uma lista";
  if (typeof value === "number") return Number.isFinite(value) ? `o número ${value}` : "um número sem valor definido";
  if (typeof value === "string") return value.length <= 30 ? `o texto "${value}"` : "um texto";
  return typeof value === "boolean" ? (value ? "verdadeiro" : "falso") : "um objeto";
}

const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === "object" && value !== null && !Array.isArray(value);
const listOf = (items: readonly unknown[]): string => items.map((item) => JSON.stringify(item)).join(", ");

export function text({ max, pattern, hint }: { max?: number; pattern?: RegExp; hint?: string } = {}): Shape<string> {
  return {
    json: { type: "string", ...(max !== undefined && { maxLength: max }), ...(pattern && { pattern: pattern.source }) },
    check(value, checker) {
      if (typeof value !== "string") return checker.mismatch("um texto", value);
      if (max !== undefined && value.length > max) checker.fail(`O texto passa de ${max} caracteres.`);
      if (pattern && !pattern.test(value)) checker.fail(hint ?? "O texto não está no formato esperado.");
      return value;
    },
  };
}

function numeric(isInteger: boolean, min: number | undefined, max: number | undefined): Shape<number> {
  const expected = isInteger ? "um número inteiro" : "um número";
  return {
    json: { type: isInteger ? "integer" : "number", ...(min !== undefined && { minimum: min }), ...(max !== undefined && { maximum: max }) },
    check(value, checker) {
      // JSON não tem infinito, mas o documento também pode vir de outro código.
      if (typeof value !== "number" || !(isInteger ? Number.isSafeInteger(value) : Number.isFinite(value))) return checker.mismatch(expected, value);
      if (min !== undefined && value < min) checker.fail(`O menor valor aceito é ${min}.`);
      if (max !== undefined && value > max) checker.fail(`O maior valor aceito é ${max}.`);
      return value;
    },
  };
}

export const number = (min?: number, max?: number): Shape<number> => numeric(false, min, max);
export const integer = (min?: number, max?: number): Shape<number> => numeric(true, min, max);

export const boolean: Shape<boolean> = {
  json: { type: "boolean" },
  check: (value, checker) => (typeof value === "boolean" ? value : checker.mismatch("verdadeiro ou falso", value)),
};

/** Um valor simples qualquer entre os tipos dados. */
export function scalar<const Kinds extends readonly ("string" | "number" | "boolean" | "null")[]>(...kinds: Kinds): Shape<ScalarOf<Kinds[number]>> {
  const names = { string: "um texto", number: "um número", boolean: "verdadeiro ou falso", null: "nulo" };
  const expected = kinds.map((kind) => names[kind]).join(", ");
  return {
    json: { type: kinds },
    check(value, checker) {
      const kind = value === null ? "null" : typeof value;
      if (!(kinds as readonly string[]).includes(kind) || (kind === "number" && !Number.isFinite(value))) return checker.mismatch(expected, value);
      return value as ScalarOf<Kinds[number]>;
    },
  };
}
type ScalarOf<Kind> = Kind extends "string" ? string : Kind extends "number" ? number : Kind extends "boolean" ? boolean : null;

export function literal<const Value extends string | number>(expected: Value): Shape<Value> {
  return {
    json: { type: typeof expected, const: expected },
    check: (value, checker) => (value === expected ? expected : checker.mismatch(JSON.stringify(expected), value)),
  };
}

export function oneOf<const Values extends readonly string[]>(...values: Values): Shape<Values[number]> {
  return {
    json: { type: "string", enum: values },
    check: (value, checker) => ((values as readonly unknown[]).includes(value) ? (value as Values[number]) : checker.mismatch(`uma destas opções: ${listOf(values)}`, value)),
  };
}

export function list<Out, In>(item: Shape<Out, In>, { min, max }: { min?: number; max?: number } = {}): Shape<Out[], In[]> {
  return {
    json: { ...(min !== undefined && { minItems: min }), ...(max !== undefined && { maxItems: max }), type: "array", items: item.json },
    check(value, checker) {
      if (!Array.isArray(value)) return checker.mismatch("uma lista", value);
      if (min !== undefined && value.length < min) checker.fail(`A lista precisa ter pelo menos ${min} item(ns).`);
      // Sem percorrer o resto: a lista pode ser enorme.
      if (max !== undefined && value.length > max) return checker.fail(`A lista passa de ${max} itens.`);
      // `Array.from` também visita os buracos, que `map` pularia.
      return Array.from(value, (entry, index) => checker.inside(index, item, entry));
    },
  };
}

/** Um objeto com nomes de campo livres e valores todos da mesma forma. */
export function record<Out, In>(item: Shape<Out, In>): Shape<Record<string, Out>, Record<string, In>> {
  return {
    json: { type: "object", propertyNames: { type: "string" }, additionalProperties: item.json },
    check(value, checker) {
      if (!isRecord(value)) return checker.mismatch("um objeto", value);
      const result: Record<string, Out> = {};
      for (const key of Object.keys(value)) {
        // Atribuir a este nome trocaria o protótipo do objeto, em vez de criar um campo.
        if (key === "__proto__") checker.unknownField(key);
        else result[key] = checker.inside(key, item, value[key]);
      }
      return result;
    },
  };
}

export const optional = <S extends AnyShape>(shape: S): Optional<S> => ({ optional: shape });
export const withDefault = <Out, In>(shape: Shape<Out, In>, create: () => NoInfer<Out>): Defaulted<Shape<Out, In>> => ({ defaulted: shape, create });

/** Um objeto com campos conhecidos, que guarda a descrição deles para ser estendido. */
export interface ObjectShape<F extends Fields> extends Shape<ObjectOutput<F>, ObjectInput<F>> {
  readonly fields: F;
}

/** Um objeto que só aceita os campos descritos. Um nome com erro de digitação é apontado, e não ignorado. */
export function object<const F extends Fields>(fields: F): ObjectShape<F> {
  const entries = Object.entries(fields).map(([name, field]) => {
    if ("optional" in field) return { name, shape: field.optional, isRequired: false };
    if ("defaulted" in field) return { name, shape: field.defaulted, isRequired: false, create: field.create };
    return { name, shape: field, isRequired: true };
  });
  const names = new Set(entries.map(({ name }) => name));
  const required = entries.filter(({ isRequired }) => isRequired).map(({ name }) => name);
  return {
    fields,
    json: {
      type: "object",
      properties: Object.fromEntries(entries.map(({ name, shape, create }) => [name, create ? { default: create(), ...shape.json } : shape.json])),
      ...(required.length > 0 && { required }),
      additionalProperties: false,
    },
    check(value, checker) {
      if (!isRecord(value)) return checker.mismatch("um objeto", value);
      const result: Record<string, unknown> = {};
      for (const { name, shape, isRequired, create } of entries) {
        // Um campo com `undefined` é o mesmo que nenhum campo.
        if (value[name] !== undefined || isRequired) result[name] = checker.inside(name, shape, value[name]);
        else if (create) result[name] = create();
      }
      for (const name of Object.keys(value)) if (!names.has(name)) checker.unknownField(name);
      return result as ObjectOutput<F>;
    },
  };
}

/** Uma entre várias formas de objeto. O campo `type` diz qual, e só os erros dela aparecem. */
export function variants<const Shapes extends readonly ObjectShape<{ readonly type: Shape<string> }>[]>(...shapes: Shapes): Shape<Output<Shapes[number]>, Input<Shapes[number]>> {
  const byType = new Map(shapes.map((shape) => [shape.fields.type.json.const, shape]));
  const type: Shape<never> = {
    json: {},
    check: (value, checker) => checker.mismatch(`uma destas opções: ${listOf([...byType.keys()])}`, value),
  };
  return {
    json: { oneOf: shapes.map(({ json }) => json) },
    check(value, checker) {
      if (!isRecord(value)) return checker.mismatch("um objeto", value);
      const shape = byType.get(value.type);
      return (shape ? shape.check(value, checker) : checker.inside("type", type, value.type)) as Output<Shapes[number]>;
    },
  };
}
