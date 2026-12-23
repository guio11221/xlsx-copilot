/** Marcas que identificam cada registro de um ZIP. Todos os números são little-endian. */
export const LOCAL_HEADER = 0x04034b50;
export const CENTRAL_HEADER = 0x02014b50;
export const END = 0x06054b50;
export const END_64 = 0x06064b50;
export const END_64_LOCATOR = 0x07064b50;

/** Tamanho da parte fixa de cada registro, em bytes. */
export const LOCAL_SIZE = 30;
export const CENTRAL_SIZE = 46;
export const END_SIZE = 22;
export const END_64_LOCATOR_SIZE = 20;

export const STORED = 0;
export const DEFLATED = 8;

/** Neste valor, o número de verdade está no campo de 64 bits. */
export const OVERFLOW_32 = 0xffffffff;
export const OVERFLOW_16 = 0xffff;
