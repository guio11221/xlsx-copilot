export type Attributes = Record<string, string>;

interface XmlHandler {
  /** `attributes` só é calculado quando chamado: a maioria das marcas não precisa. */
  open(name: string, attributes: () => Attributes): void;
  text?(text: string): void;
  close?(name: string): void;
}

/**
 * Percorre um XML do começo ao fim, sem montar a árvore: uma aba grande tem
 * milhões de marcas. Os nomes chegam sem prefixo, porque alguns programas
 * gravam `x:row` em vez de `row`. Não conhece DTD nem entidades externas, e
 * por isso um arquivo malicioso não consegue usá-las.
 */
export function readXml(source: string, handler: XmlHandler): void {
  let position = 0;
  /** Extensões repetem nomes conhecidos com outro sentido. São puladas inteiras. */
  let skipping = 0;
  while (position < source.length) {
    const start = source.indexOf("<", position);
    if (start !== position && !skipping) {
      handler.text?.(decodeEntities(source.slice(position, start < 0 ? source.length : start)));
    }
    if (start < 0) return;

    if (source.startsWith("<!--", start)) {
      position = after(source, "-->", start);
    } else if (source.startsWith("<![CDATA[", start)) {
      position = after(source, "]]>", start);
      if (!skipping) handler.text?.(source.slice(start + 9, position - 3));
    } else if (source[start + 1] === "?" || source[start + 1] === "!") {
      position = after(source, ">", start);
    } else {
      const end = endOfTag(source, start);
      position = end + 1;
      const isClosing = source[start + 1] === "/";
      const isEmpty = source[end - 1] === "/";
      const inside = source.slice(start + (isClosing ? 2 : 1), isEmpty ? end - 1 : end);
      const name = localName(/^[^\s]*/.exec(inside)![0]);
      if (name === "extLst") {
        if (isClosing) skipping = Math.max(skipping - 1, 0);
        else if (!isEmpty) skipping++;
        continue;
      }
      if (skipping) continue;
      if (!isClosing) handler.open(name, () => readAttributes(inside));
      if (isClosing || isEmpty) handler.close?.(name);
    }
  }
}

function after(source: string, mark: string, from: number): number {
  const at = source.indexOf(mark, from);
  return at < 0 ? source.length : at + mark.length;
}

/** O `>` que fecha a marca. Dentro das aspas de um atributo ele é só texto. */
function endOfTag(source: string, start: number): number {
  let quote = "";
  for (let index = start + 1; index < source.length; index++) {
    const char = source[index]!;
    if (quote) {
      if (char === quote) quote = "";
    } else if (char === '"' || char === "'") quote = char;
    else if (char === ">") return index;
  }
  return source.length;
}

function readAttributes(inside: string): Attributes {
  const attributes: Attributes = {};
  for (const [, name, double, single] of inside.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    attributes[localName(name!)] = decodeEntities(double ?? single ?? "");
  }
  return attributes;
}

function localName(name: string): string {
  return name.slice(name.indexOf(":") + 1);
}

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

function decodeEntities(text: string): string {
  if (!text.includes("&")) return text;
  return text.replace(/&(?:#x([0-9a-f]{1,6})|#(\d{1,7})|(\w+));/gi, (match, hex?: string, decimal?: string, name?: string) => {
    if (name !== undefined) return ENTITIES[name] ?? match;
    const code = hex !== undefined ? parseInt(hex, 16) : Number(decimal);
    return code <= 0x10ffff ? String.fromCodePoint(code) : "";
  });
}

/** Lê o valor de um atributo lógico, que pode vir como `1` ou `true`. */
export const isTrue = (value: string | undefined): boolean => value === "1" || value === "true";

/** Uma marca com tudo que há dentro dela. */
export interface XmlNode {
  name: string;
  attributes: Attributes;
  children: XmlNode[];
  text: string;
}

/** Monta a árvore de um XML pequeno, como o de um gráfico. Abas usam `readXml`, que não a guarda. */
export function parseTree(source: string): XmlNode {
  const root: XmlNode = { name: "", attributes: {}, children: [], text: "" };
  const open = [root];
  readXml(source, {
    open(name, attributes) {
      const node: XmlNode = { name, attributes: attributes(), children: [], text: "" };
      open.at(-1)!.children.push(node);
      open.push(node);
    },
    text(content) {
      open.at(-1)!.text += content;
    },
    close() {
      if (open.length > 1) open.pop();
    },
  });
  return root;
}

/** Segue um caminho de marcas a partir de uma. @example child(ser, "tx", "strRef", "f") */
export function child(node: XmlNode | undefined, ...names: string[]): XmlNode | undefined {
  return names.reduce<XmlNode | undefined>((current, name) => current?.children.find((candidate) => candidate.name === name), node);
}

/** Todas as marcas com esse nome, em qualquer profundidade. Não procura dentro das que encontrar. */
export function descendants(node: XmlNode, name: string): XmlNode[] {
  const found: XmlNode[] = [];
  // Com uma pilha, um XML com marcas aninhadas demais não estoura a memória das chamadas.
  const pending = [...node.children].reverse();
  while (pending.length > 0) {
    const current = pending.pop()!;
    if (current.name === name) found.push(current);
    else for (let index = current.children.length - 1; index >= 0; index--) pending.push(current.children[index]!);
  }
  return found;
}
