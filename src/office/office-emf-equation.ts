import { GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { decodeSymbol, hasPua } from '../font/symbol-maps.js';
import { validateEmf } from './office-metafile.js';
import { inspectEmf, type MetafileFontUsage } from './office-metafile-inspect.js';
import { placedEquation, type EquationGlyph, type MathRule } from './office-metafile-equation.js';

const invalid = Symbol();
const reject = (): never => { throw invalid; };
const state = new Set([9, 10, 11, 12, 13, 14, 17, 18, 19, 20, 21, 22, 24, 25, 27, 28, 33, 34, 35, 36,
  37, 38, 39, 40, 48, 58, 70, 75, 82, 98, 115]);

function unicode(value: string, font: MetafileFontUsage): string {
  if (font.canonicalSymbol || font.charset === GDI_CHARSET_SYMBOL) {
    return [...value].map(c => decodeSymbol(font.faceName, c.codePointAt(0)!.toString(16))[0] ?? reject()).join('');
  }
  if (hasPua(value) || /[\u0000-\u001f\ud800-\udfff\ufffd]/u.test(value)) reject();
  return value;
}

// Only for a preview already bound to a source equation object. A shared
// positive axis-aligned transform preserves the logical positions. State
// changes between marks, alternate renderings and arbitrary paths are unsafe.
export function emfEquationReading(data: Buffer) {
  if (data.length < 108 || data.length > 65536 || data.readUInt32LE(0) !== 1 || data.readUInt32LE(40) !== 0x464d4520) return;
  try {
    validateEmf(data, reject);
    const runs: EquationGlyph[] = [], rules: MathRule[] = [];
    let begun = false, ended = false, aligned = false;
    let previous = 0, pen = 0, width = 0, selectedPen = false, saved = 0;
    let start: { left: number; y: number; pos: number } | undefined;
    inspectEmf(data, (pos, type, size, selected) => {
      const u32 = (i: number) => i + 4 <= size ? data.readUInt32LE(pos + i) : reject();
      const i32 = (i: number) => u32(i) | 0;
      if (type === 84 || type === 54) {
        if (ended) reject();
        begun = true;
      } else if (!state.has(type)) reject();
      else if (begun && type !== 37 && type !== 40 && type !== 82) ended = true;
      if (type === 33) saved++;
      if (type === 34) {
        if (!begun || i32(8) !== -1 || --saved < 0) reject();
      }
      if (type === 22) aligned = u32(8) === 24;
      if (type === 115 && u32(8) || type === 75 && u32(8)) reject();
      if (type === 70 && (u32(12) !== 0x43494447 || ![2, 3].includes(u32(16)))) reject();
      if (type === 17 && ![1, 7, 8].includes(u32(8)) || (type === 9 || type === 11) && (i32(8) <= 0 || i32(12) <= 0)) reject();
      if (type === 35 || type === 36) {
        if (size < 32 || type === 36 && u32(32) !== 4) reject();
        const m = Array.from({ length: 6 }, (_, i) => data.readFloatLE(pos + 8 + 4 * i));
        if (!m.every(Number.isFinite) || m[0]! <= 0 || m[3]! <= 0 || m[1] || m[2]) reject();
      }
      if (type === 38) {
        pen = u32(8);
        width = u32(12) === 0 ? i32(16) : 0;
        selectedPen = false;
      }
      if (type === 37 && !begun) selectedPen = pen > 0 && u32(8) === pen;
      if (type === 27) start = { left: i32(8), y: i32(12), pos };
      if (type === 54) {
        if (previous !== 27 || !start || !selectedPen || width <= 0 || start.y !== i32(12) || rules.length) return reject();
        rules.push({ ...start, right: i32(8), width });
      }
      if (type === 84) {
        const count = u32(44), offset = u32(48);
        if (!aligned || !selected || count < 1 || count > 256 || offset < 76 || offset % 2 || offset + 2 * count > size
          || u32(52) || runs.length >= 256) return reject();
        const font = selected.offset;
        const height = -data.readInt32LE(font + 12);
        if (height <= 0 || data.readInt32LE(font + 20) || data.readInt32LE(font + 24)) reject();
        const text = unicode(data.toString('utf16le', pos + offset, pos + offset + 2 * count), selected.font);
        if (!text) reject();
        runs.push({ x: i32(36), y: i32(40), text, height, font: selected.font.faceName, pos });
      }
      previous = type;
    });
    if (!saved) return placedEquation(runs, rules, true);
  } catch (error) {
    if (error !== invalid) throw error;
  }
}
