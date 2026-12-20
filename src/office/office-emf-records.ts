import { GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { decodeSymbol, hasPua } from '../font/symbol-maps.js';
import { inspectEmf, type MetafileFontUsage } from './office-metafile-inspect.js';
import { validateEmf } from './office-metafile.js';

export const MAX_EMF_READING = 512 * 1024;
export interface EmfRecord {
  pos: number;
  type: number;
  raw: Buffer;
  font?: { font: MetafileFontUsage; offset: number };
}

const unsupported = Symbol();
const reject = (): never => { throw unsupported; };

// Only read records inside the verified EMF envelope. Keep the exact
// offsets into the original picture for provenance and inline groups.
export function emfRecords(data: Buffer) {
  if (data.length < 108 || data.length > MAX_EMF_READING || data.readUInt32LE(0) !== 1
    || data.readUInt32LE(40) !== 0x464d4520 || data.readUInt32LE(52) > 8192) return;
  try {
    validateEmf(data, reject);
    const records: EmfRecord[] = [];
    inspectEmf(data, (pos, type, size, font) => records.push({ pos, type, raw: data.subarray(pos, pos + size), font }));
    if (records.length === data.readUInt32LE(52) - 1 && records.at(-1)?.type === 14) return records;
  } catch (error) {
    if (error !== unsupported) throw error;
  }
}

export const groupMarker = (r: EmfRecord, kind: number) => r.type === 70 && r.raw.length >= 20
  && r.raw.readUInt32LE(12) === 0x43494447 && r.raw.readUInt32LE(16) === kind;

export function emfUnicode(value: string, font: MetafileFontUsage) {
  if (font.canonicalSymbol || font.charset === GDI_CHARSET_SYMBOL) {
    let text = '';
    for (const c of value) {
      const glyph = decodeSymbol(font.faceName, c.codePointAt(0)!.toString(16))[0];
      if (glyph === undefined) return;
      text += glyph;
    }
    return text;
  }
  if (!hasPua(value) && !/[\u0000-\u001f\ud800-\udfff\ufffd]/u.test(value)) return value;
}

export function emfText(record: EmfRecord) {
  const { raw, font } = record;
  if (!font || raw.length < 76 || ![0, 4].includes(raw.readUInt32LE(52))) return;
  const count = raw.readUInt32LE(44), src = raw.readUInt32LE(48);
  if (!count || count > 2048 || src < 76 || src % 2 || src + count * 2 > raw.length) return;
  return emfUnicode(raw.toString('utf16le', src, src + count * 2), font.font);
}

export function* plusObjects({ raw }: EmfRecord) {
  // EMF+ record lengths, alignment and payload sizes are checked by validateEmf.
  if (raw.readUInt32LE(12) !== 0x2b464d45) return;
  for (let i = 16, end = 12 + raw.readUInt32LE(8); i < end; i += raw.readUInt32LE(i + 4)) {
    yield { type: raw.readUInt16LE(i), flags: raw.readUInt16LE(i + 2),
      payload: raw.subarray(i + 12, i + 12 + raw.readUInt32LE(i + 8)) };
  }
}
