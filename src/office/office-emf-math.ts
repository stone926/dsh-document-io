import { decodeGdiText, GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { decodeSymbol } from '../font/symbol-maps.js';
import { emfText, plusObjects, type EmfRecord } from './office-emf-records.js';
import { inspectWmf } from './office-metafile-inspect.js';
import { validatePlaceableWmf } from './office-metafile.js';
import { MAX_MATH_WMF_BYTES, wmfMathType } from './office-wmf-reading.js';
import type { OfficeBox } from './office-reading-order.js';

const unsupported = Symbol();
const reject = (): never => { throw unsupported; };
const gdiState = new Set([9, 10, 11, 12, 17, 18, 20, 22, 24, 25, 33, 34, 37, 38, 39, 40, 48, 70, 75, 82, 98]);
const wmfState = new Set([0, 0x102, 0x201, 0x12e, 0x20b, 0x20c, 0x209, 0x12d, 0x1f0, 0x231, 0x2fa, 0x2fb, 0x2fc, 0x626]);

// EmfPlusMetafile stores the standard WMF length separately from its
// placeable header. GDI+ uses a 24-byte aligned header here. Only remove
// alignment bytes. All WMF records, including the final EOF, are required.
function analysisFrame(payload: Buffer) {
  if (payload.length < 64 || payload.readUInt32LE(16) !== 0x9ac6cdd7) return;
  const length = payload.readUInt32LE(12);
  const end = 16 + 24 + length;
  if (length > MAX_MATH_WMF_BYTES - 22 || length < 24 || length % 2 || payload.readUInt16LE(38)
    || payload.length !== end + length % 4 || end !== payload.length && payload.readUInt16LE(end)
    || payload.readUInt32LE(46) * 2 !== length || payload.readUInt32LE(end - 6) !== 3 || payload.readUInt16LE(end - 2)) return;
  return Buffer.concat([payload.subarray(16, 38), payload.subarray(40, end)]);
}

function displayedWmf(data: Buffer) {
  const operations: (string | number)[] = [], text = new Map<number, string>();
  validatePlaceableWmf(data, reject, (pos, type, words) => {
    if (type === 0x214 || type === 0x213) {
      if (words !== 5) reject();
      operations.push(type === 0x214 ? 27 : 54, data.readInt16LE(pos + 8), data.readInt16LE(pos + 6));
    } else if (type === 0x324) {
      if (words < 7 || data.readUInt16LE(pos + 6) * 2 + 4 !== words) reject();
      operations.push(86, data.toString('hex', pos + 8, pos + words * 2));
    } else if (type === 0xa32) {
      if (words < 8 || data.readUInt32LE(pos + 6) || data.readUInt16LE(pos + 12)) reject();
      operations.push(84, pos);
    } else if (!wmfState.has(type) || type === 0x626 && data.readUInt16LE(pos + 6) !== 15) reject();
  });
  inspectWmf(data, ({ pos, bytes, font }) => {
    let value = '';
    if (font.canonicalSymbol || font.charset === GDI_CHARSET_SYMBOL) {
      for (const code of bytes) value += decodeSymbol(font.faceName, code.toString(16))[0] ?? reject();
    } else value = decodeGdiText(bytes, font.charset, font.faceName);
    if (!value || value.includes('\ufffd')) reject();
    text.set(pos, value);
  });
  return { operations, text };
}

// EMF+ embeds a metafile object and draws it by ID. Its alternative GDI
// rendering must paint exactly the same strokes, glyphs and positions.
// This prevents a nearby formula or an unused object from supplying text.
function matchingGdi(records: EmfRecord[], data: Buffer) {
  const { operations, text } = displayedWmf(data);
  let index = 0, saves = 0, glyphs = 0;
  for (const record of records) {
    const { type, raw } = record;
    if (gdiState.has(type)) {
      if (type === 33) saves++;
      if (type === 34 && (raw.length < 12 || raw.readInt32LE(8) !== -1 || --saves < 0)) return false;
      continue;
    }
    if (type !== operations[index++]) return false;
    if (type === 27 || type === 54) {
      if (raw.length !== 16 || raw.readInt32LE(8) !== operations[index++] || raw.readInt32LE(12) !== operations[index++]) return false;
    } else if (type === 86) {
      if (raw.length < 32 || raw.readUInt32LE(24) * 4 + 28 !== raw.length || raw.toString('hex', 28) !== operations[index++]) return false;
    } else if (type === 84) {
      const value = emfText(record);
      if (!value || raw.readUInt32LE(52) || raw.readInt32LE(36) || raw.readInt32LE(40)
        || value !== text.get(Number(operations[index++]))) return false;
      glyphs++;
    } else return false;
  }
  return !saves && glyphs > 0 && index === operations.length;
}

export function groupMath(records: EmfRecord[], bounds: OfficeBox, source: 'original' | 'normalized') {
  let id: number | undefined, picture: Buffer | undefined, drawn = false, offset = 0;
  for (const record of records) {
    if (record.type !== 70) continue;
    for (const { type, flags, payload } of plusObjects(record)) {
      if (type === 0x4008 && (flags & 0x7f00) === 0x500) {
        if (picture || flags & 0x80c0 || payload.length < 66 || payload.readUInt32LE(4) !== 2
          || payload.readUInt32LE(8) !== 2) return;
        id = flags & 63;
        picture = analysisFrame(payload);
        if (!picture) return;
        offset = record.pos + payload.byteOffset - record.raw.byteOffset + 16 + 2;
      } else if (type === 0x401b) {
        if (!picture || drawn || flags !== id || payload.length !== 52 || payload.readUInt32LE(4) !== 2
          || payload.readFloatLE(8) !== 0 || payload.readFloatLE(12) !== 0 || payload.readUInt32LE(24) !== 3) return;
        const width = picture.readInt16LE(10) - picture.readInt16LE(6), height = picture.readInt16LE(12) - picture.readInt16LE(8);
        if (width <= 0 || height <= 0 || payload.readFloatLE(16) !== width || payload.readFloatLE(20) !== height) return;
        const [l, t, r, b] = bounds;
        if (![l, t, r, t, l, b].every((v, i) => Math.abs(payload.readFloatLE(28 + i * 4) - v) <= 2)) return;
        drawn = true;
      } else if (![0x4021, 0x402a, 0x402c, 0x4004].includes(type) && !(type === 0x4008 && flags >>> 8 === 8 && (flags & 255) !== id)) return;
    }
  }
  if (!picture || !drawn) return;
  const math = wmfMathType(picture, source);
  if (!math) return;
  try {
    if (matchingGdi(records, picture)) return { formula: math.text, bounds, offset: offset + math.offset, length: math.length };
  } catch (error) {
    if (error !== unsupported) throw error;
  }
}
