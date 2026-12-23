import { deflateRawSync } from "node:zlib";
import { describe, expect, it } from "vitest";
import { createZip, openZip, ZipError } from "../src/index.ts";
import { crc32 } from "../src/crc32.ts";

/**
 * Feito pelo Python, sem voltar atrás na gravação: os tamanhos vêm depois de cada
 * arquivo. Tem uma pasta, um arquivo sem compressão e um comentário no fim.
 */
const STREAMED = Buffer.from(
  "UEsDBBQACAAIABRzl10AAAAAAAAAAAAAAAAFAAAAYS50eHTLz0lUyEfDAFBLBwiYLJV9CAAAABQAAABQSwMEFAAIAAgAFHOXXQAAAAAAAAAAAAAAAAYAAABwYXN0YS8DAFBLBwgAAAAAAgAAAAAAAABQSwMEFAAICAAAFHOXXQAAAAAAAAAAAAAAABAAAABwYXN0YS9hw6fDo28udHh0w6lQSwcIPo0EDgIAAAACAAAAUEsBAhQAFAAIAAgAFHOXXZgslX0IAAAAFAAAAAUAAAAAAAAAAAAAAIABAAAAAGEudHh0UEsBAhQAFAAIAAgAFHOXXQAAAAACAAAAAAAAAAYAAAAAAAAAAAAQAP1BOwAAAHBhc3RhL1BLAQIUABQACAgAABRzl10+jQQOAgAAAAIAAAAQAAAAAAAAAAAAAACAAXEAAABwYXN0YS9hw6fDo28udHh0UEsFBgAAAAADAAMApQAAALEAAAANAHVtIGNvbWVudGFyaW8=",
  "base64",
);

const read = async (file: Uint8Array) => Object.fromEntries(await Promise.all(openZip(file).map(async ({ path, text }) => [path, await text()] as const)));
/** Onde começa o registro com a marca dada, a partir do fim. */
const find = (file: Uint8Array, mark: number) => {
  const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
  for (let at = file.length - 4; at >= 0; at--) if (view.getUint32(at, true) === mark) return { at, view };
  throw new Error("sem a marca");
};
const CENTRAL = 0x02014b50;
const END = 0x06054b50;

describe("gravar", () => {
  it("volta igual, com acentos, vazio e em pedaços", async () => {
    const big = Array.from({ length: 40_000 }, (_, index) => `linha ${index} ção 😀\n`);
    const file = await createZip([{ path: "[a].xml", content: "<a/>" }, { path: "pasta/ação.txt", content: "" }, { path: "grande.txt", content: big }]);
    expect(await read(file)).toEqual({ "[a].xml": "<a/>", "pasta/ação.txt": "", "grande.txt": big.join("") });
    expect(file.length).toBeLessThan(big.join("").length / 3);
  });

  it("não quebra um caractere que caia entre dois pedaços", async () => {
    // O pedaço tem 131072 letras: aqui cada um termina ao lado de um emoji.
    const content = ["x".repeat(131_071), "😀", "y".repeat(131_070), "😀", "fim"];
    expect(await read(await createZip([{ path: "a", content }]))).toEqual({ a: content.join("") });
  });

  it("gera sempre os mesmos bytes, e aceita não ter nada", async () => {
    const files = [{ path: "a", content: "b" }];
    expect(await createZip(files)).toEqual(await createZip(files));
    expect(openZip(await createZip([]))).toEqual([]);
  });

  it("propaga um erro ao gerar o conteúdo", async () => {
    const content = (function* () {
      yield "a";
      throw new Error("defeito");
    })();
    await expect(createZip([{ path: "a", content }])).rejects.toThrow("defeito");
  });

  it("calcula o CRC-32 do padrão", () => {
    expect(crc32(new TextEncoder().encode("123456789"))).toBe(0xcbf43926);
    expect(crc32(new TextEncoder().encode("6789"), crc32(new TextEncoder().encode("12345")))).toBe(0xcbf43926);
  });
});

describe("abrir", () => {
  it("lê um arquivo de outro programa", async () => {
    expect(await read(STREAMED)).toEqual({ "a.txt": "ola ".repeat(5), "pasta/ação.txt": "é" });
  });

  it("aceita algo colado antes do ZIP", async () => {
    expect(await read(Buffer.concat([Buffer.from("lixo antes"), STREAMED]))).toMatchObject({ "pasta/ação.txt": "é" });
  });

  it("lê os números de 64 bits", async () => {
    const source = await createZip([{ path: "a", content: "conteúdo" }]);
    const { at: central } = find(source, CENTRAL);
    const { at: end } = find(source, END);
    const size = new DataView(source.buffer).getUint32(central + 24, true);
    // Reescreve o índice como quem grava tudo em 64 bits.
    const entry = Buffer.concat([source.subarray(central, end), Buffer.alloc(12)]);
    entry.writeUInt32LE(0xffffffff, 24);
    entry.writeUInt16LE(12, 30);
    entry.writeUInt16LE(1, 47);
    entry.writeUInt16LE(8, 49);
    entry.writeBigUInt64LE(BigInt(size), 51);
    const end64 = Buffer.alloc(56);
    end64.writeUInt32LE(0x06064b50, 0);
    end64.writeBigUInt64LE(1n, 32);
    end64.writeBigUInt64LE(BigInt(entry.length), 40);
    end64.writeBigUInt64LE(BigInt(central), 48);
    const locator = Buffer.alloc(20);
    locator.writeUInt32LE(0x07064b50, 0);
    locator.writeBigUInt64LE(BigInt(central + entry.length), 8);
    const last = Buffer.alloc(22, 0xff);
    last.writeUInt32LE(END, 0);
    last.writeUInt16LE(0, 20);
    expect(await read(Buffer.concat([source.subarray(0, central), entry, end64, locator, last]))).toEqual({ a: "conteúdo" });
  });

  it("recusa o que não é ZIP, em qualquer corte", async () => {
    for (const bytes of [new Uint8Array(), Buffer.from("PK"), Buffer.alloc(100)]) expect(() => openZip(bytes)).toThrow(ZipError);
    // Sem o comentário do fim, de 13 bytes, o conteúdo ainda está inteiro.
    for (let length = 0; length < STREAMED.length - 13; length++) await expect(async () => read(STREAMED.subarray(0, length)), String(length)).rejects.toThrow(ZipError);
  });

  it("nenhum byte trocado derruba a leitura nem passa por outro conteúdo", async () => {
    const file = await createZip([{ path: "a", content: "conteúdo ".repeat(20) }]);
    for (let at = 0; at < file.length; at++) {
      const changed = file.slice();
      changed[at]! ^= 0xff;
      try {
        for (const [, text] of Object.entries(await read(changed))) expect(text).toBe("conteúdo ".repeat(20));
      } catch (error) {
        expect(error, String(at)).toBeInstanceOf(ZipError);
      }
    }
  });

  it("para no tamanho declarado, sem abrir uma bomba inteira", async () => {
    const file = await createZip([{ path: "a", content: "x" }]);
    const bomb = deflateRawSync(Buffer.alloc(50_000_000));
    const { at: central } = find(file, CENTRAL);
    const local = Buffer.from(file.subarray(0, 31));
    const index = Buffer.from(file.subarray(central, central + 47));
    index.writeUInt32LE(bomb.length, 20);
    const end = Buffer.from(file.subarray(central + 47));
    end.writeUInt32LE(31 + bomb.length, 16);
    const before = process.memoryUsage().rss;
    await expect(read(Buffer.concat([local, bomb, index, end]))).rejects.toThrow(ZipError);
    expect(process.memoryUsage().rss - before).toBeLessThan(30_000_000);
  });

  it("avisa de senha e de compressão desconhecida", async () => {
    const file = await createZip([{ path: "a", content: "x" }]);
    const change = (offset: number, value: number) => {
      const copy = file.slice();
      const { at, view } = find(copy, CENTRAL);
      view.setUint16(at + offset, value, true);
      return read(copy);
    };
    await expect(change(8, 1)).rejects.toThrow("senha");
    await expect(change(10, 14)).rejects.toThrow("compressão");
  });
});
