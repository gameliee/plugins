// Windows code pages for CSV files saved by Excel on Windows, as small byte -> code point tables.
// The runtime offers no TextDecoder for them. A byte the code page leaves undefined is refused.

export type Encoding = 'utf-8' | 'windows-1252' | 'windows-1258';
export const ENCODINGS: Encoding[] = ['utf-8', 'windows-1252', 'windows-1258'];

// Bytes 0x80 to 0x9F, 0 for undefined. The rest of 1252 is Latin-1 (byte = code point).
const HIGH_1252 = [
  0x20ac, 0, 0x201a, 0x0192, 0x201e, 0x2026, 0x2020, 0x2021, 0x02c6, 0x2030, 0x0160, 0x2039, 0x0152, 0, 0x017d, 0,
  0, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x02dc, 0x2122, 0x0161, 0x203a, 0x0153, 0, 0x017e, 0x0178,
];
// 1258 differs from 1252 at 0x8A, 0x8E, 0x9A, 0x9E (undefined) and at these bytes of 0xA0 to 0xFF (Vietnamese letters and
// combining tone marks).
const HIGH_1258 = HIGH_1252.map((cp, i) => [0x8a, 0x8e, 0x9a, 0x9e].includes(0x80 + i) ? 0 : cp);
const LETTERS_1258: Record<number, number> = {
  0xc3: 0x0102, 0xcc: 0x0300, 0xd0: 0x0110, 0xd2: 0x0309, 0xd5: 0x01a0, 0xdd: 0x01af, 0xde: 0x0303,
  0xe3: 0x0103, 0xec: 0x0301, 0xf0: 0x0111, 0xf2: 0x0323, 0xf5: 0x01a1, 0xfd: 0x01b0, 0xfe: 0x20ab,
};

function table(high: number[], letters: Record<number, number>): Uint16Array {
  return Uint16Array.from({ length: 256 }, (_, byte) =>
    byte < 0x80 ? byte : byte < 0xa0 ? high[byte - 0x80] : letters[byte] ?? byte);
}

const tables = { 'windows-1252': table(HIGH_1252, {}), 'windows-1258': table(HIGH_1258, LETTERS_1258) };

export function decodeCodePage(bytes: Uint8Array, encoding: 'windows-1252' | 'windows-1258'): string {
  const map = tables[encoding];
  const units = new Uint16Array(bytes.length);
  for (let i = 0; i < bytes.length; i++) {
    const unit = map[bytes[i]];
    // Only bytes 0x80 to 0x9F can map to 0, and 0 itself maps to 0.
    if (unit === 0 && bytes[i] !== 0) throw Error(`This file is not in the ${encoding} encoding. Choose another encoding, or save it from Excel as CSV UTF-8.`);
    units[i] = unit;
  }
  const chunks: string[] = [];
  for (let k = 0; k < units.length; k += 8192) chunks.push(String.fromCharCode.apply(null, units.subarray(k, k + 8192) as unknown as number[]));
  const text = chunks.join('');
  // Windows-1258 writes most Vietnamese tone marks as combining characters.
  return encoding === 'windows-1258' ? text.normalize('NFC') : text;
}
