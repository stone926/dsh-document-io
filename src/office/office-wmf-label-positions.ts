import { decodeGdiText, GDI_CHARSET_GB2312, GDI_CHARSET_ANSI } from '../font/font-charset.js';
import { inspectWmf } from './office-metafile-inspect.js';
import { validatePlaceableWmf } from './office-metafile.js';
import { characterPacket, displayWmf } from './office-wmf-charset.js';
import type { PreviewGlyph } from './office-preview-labels.js';

const invalid = Symbol();
const reject = (): never => { throw invalid; };
const settings = new Set([0, 0x35, 0xf7, 0x102, 0x12d, 0x1f0, 0x234, 0x2fa, 0x2fb, 0x2fc]);
// Two shafts (move and line), two heads and a three-sided outline.
const maxSignRecords = 2 * 2 + 2 + 3 * 2;
const strokes = new Set([0x213, 0x214, 0x324, 0x325, 0x418, 0x41b, 0x61c]);

// Accept only absolute, horizontal packets in a single visible frame.
// WMF and EMF use different records to express the same baseline geometry.
export function wmfLabelPositions(source: Buffer) {
  if (source.length < 44 || source.length > 128 * 1024) return;
  const glyphs: PreviewGlyph[] = [];
  const w = source.readInt16LE(10), h = source.readInt16LE(12);
  if (w <= 0 || h <= 0 || source.readUInt32LE(6)) return;
  const drawing: number[] = [];
  let count = 0, records = 0, align = 0, frame = false, arrow = true;
  try {
    validatePlaceableWmf(source, reject, (pos, type, words) => {
      if (++records > 8192) reject();
      if (type === 0x103) {
        if (count || words < 4 || source.readUInt16LE(pos + 6) !== 8) reject();
      } else if (type === 0x20b || type === 0x20c) {
        if (count || words < 5) reject();
        if (type === 0x20b) {
          if (source.readUInt32LE(pos + 6)) reject();
        } else frame = source.readInt16LE(pos + 6) === h && source.readInt16LE(pos + 8) === w;
      } else if (type === 0x12e && words >= 4) align = source.readUInt16LE(pos + 6);
      else if (type === 0x209 && words >= 5) {
        if (source.readUInt32LE(pos + 6)) reject();
      } else if (type === 0x521) {
        if (align !== 24 || !frame || words !== 7 || ++count > 512) reject();
      } else if (strokes.has(type)) {
        if (!frame || drawing.length >= maxSignRecords) arrow = false;
        if (drawing.length < maxSignRecords) drawing.push(pos);
      } else if (type === 0x2fa && (words < 8 || source.readUInt16LE(pos + 6) === 5)) arrow = false;
      else if (!settings.has(type)) reject();
    });
    if (!count) return;
    const data = displayWmf(source);
    inspectWmf(data, run => {
      const { font, bytes, pos } = run;
      const packet = characterPacket(data, run) ?? reject();
      const { em: height, x, y } = packet;
      if (font.canonicalSymbol || ![GDI_CHARSET_GB2312, GDI_CHARSET_ANSI].includes(font.charset)
        || x < 0 || x >= w || y <= 0 || y > h || !height) reject();
      const text = decodeGdiText(bytes, font.charset, font.faceName);
      if (text.length !== 1 || !/^[\x20-\x7e\p{Script=Han}\u3000-\u303f\uff01-\uff5e①-⑳]$/u.test(text)) reject();
      glyphs.push({ text, x, y, height, offset: pos, group: 0 });
    });
    if (glyphs.length === count) return { glyphs, shapes: !!drawing.length, drawing: arrow ? drawing : undefined };
  } catch (error) {
    if (error !== invalid) throw error;
  }
}
