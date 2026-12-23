import type { CellStyle } from "@xlsx-copilot/core";
import type { ByteReader } from "../binary/byte-reader.ts";
import { toFontStyle } from "../binary/font.ts";
import { readNumberFormat } from "../number-format.ts";
import { toReadStyle, type BinaryLook } from "../raw.ts";
import { readColor, type ReadStyle } from "../styles.ts";
import { readRecords, wideText } from "./records.ts";

const SOLID = 1;
const FRAMES = ["top", "bottom", "left", "right"] as const;

/** Lê `styles.bin`. A posição na lista é o número que as células citam. */
export function readXlsbStyles(bytes: Uint8Array, theme: readonly string[]): ReadStyle[] {
  const formats = new Map<number, string>();
  const fonts: CellStyle[] = [];
  const fills: (string | undefined)[] = [];
  const borders: BinaryLook["borders"][] = [];
  const styles: ReadStyle[] = [];
  // Os mesmos registros descrevem antes os estilos com nome, que as células não citam.
  let inCells = false;

  for (const { id, reader } of readRecords(bytes)) {
    switch (id) {
      case 44:
        formats.set(reader.u16(), wideText(reader));
        break;
      case 43: {
        const [height, flags, weight] = [reader.u16(), reader.u16(), reader.u16()];
        reader.skip(2);
        const underline = reader.u8();
        reader.skip(3);
        const color = readBinaryColor(reader, theme);
        reader.skip(1);
        fonts.push(toFontStyle({ height, flags, weight, underline, color, name: wideText(reader) }));
        break;
      }
      case 45: {
        const pattern = reader.u32();
        const color = readBinaryColor(reader, theme);
        fills.push(pattern === SOLID ? color : undefined);
        break;
      }
      case 46:
        reader.skip(1);
        borders.push(
          FRAMES.map((side) => {
            const line = reader.u8();
            reader.skip(1);
            return { side, line, color: readBinaryColor(reader, theme) };
          }),
        );
        break;
      case 617:
        inCells = true;
        break;
      case 618:
        inCells = false;
        break;
      case 47: {
        if (!inCells) break;
        reader.skip(2);
        const [format, font, fill, border] = [reader.u16(), reader.u16(), reader.u16(), reader.u16()];
        reader.skip(2);
        const flags = reader.u16();
        styles.push(
          toReadStyle({
            font: fonts[font],
            fill: fills[fill],
            borders: borders[border] ?? [],
            horizontal: flags & 7,
            vertical: (flags >> 3) & 7,
            wrap: (flags & 0x40) !== 0,
            number: readNumberFormat(format, formats),
          }),
        );
        break;
      }
    }
  }
  return styles;
}

function readBinaryColor(reader: ByteReader, theme: readonly string[]): string | undefined {
  const type = reader.u8() >> 1;
  const index = reader.u8();
  const tint = String(reader.i16() / 32_767);
  const rgb = [...reader.bytes(4)].slice(0, 3).map((channel) => channel.toString(16).padStart(2, "0")).join("");
  if (type === 1) return readColor({ indexed: String(index), tint }, theme);
  if (type === 2) return readColor({ rgb, tint }, theme);
  return type === 3 ? readColor({ theme: String(index), tint }, theme) : undefined;
}
