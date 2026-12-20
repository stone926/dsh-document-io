import { decodeGdiText, GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { inspectWmf, type WmfTextRecord } from './office-metafile-inspect.js';
import { visitWmf } from './office-metafile.js';

// A single punctuation mark or Han character may be a complete inline
// MathType picture. Read only literal, single-token MathML and require
// independently matching painted text. The XML is never executed or loaded.
function mathToken(data: Buffer, start: number, length: number) {
  if (length > 1024) return;
  const xml = data.toString('utf8', start, start + length).trim()
    .replace(/^<\?xml version="1\.0"\?>\s*/u, '').replace(/<!--[^<>]*-->/gu, '').trim();
  const token = /^<math (?:display=(['"])(?:block|inline)\1 )?xmlns=(['"])http:\/\/www\.w3\.org\/1998\/Math\/MathML\2>\s*<(mi|mo|mn|mtext)>([^<&]|&#x[\da-fA-F]{1,6};|&#\d{1,7};)<\/\3>\s*<\/math>$/u.exec(xml)?.[4];
  if (!token) return;
  const code = token.startsWith('&#x') ? parseInt(token.slice(3), 16) : token.startsWith('&#') ? parseInt(token.slice(2), 10) : token.codePointAt(0)!;
  if (code > 0x10ffff) return;
  const text = String.fromCodePoint(code);
  if (/^[\p{Script=Han}\p{P}\d]$/u.test(text)) return text;
}

const notGlyph = Symbol();
const reject = (): never => { throw notGlyph; };
const modes = new Set([0, 0x102, 0x201, 0x12e, 0x209, 0x214, 0x2fb, 0x12d, 0x1f0, 0x626]);

// Called after checking the complete placeable WMF and application records.
// A second paint operation, glyph indices, rotation or non-black text
// invalidates this very small reading grammar.
export function wmfInlineGlyph(data: Buffer, offset: number, length: number) {
  const text = mathToken(data, offset, length);
  if (!text || data.length > 8192) return;
  let painted = false, aligned = false, positioned = false;
  try {
    visitWmf(data, 22, reject, (pos, type, words) => {
      if (type === 0xa32) {
        if (painted || !positioned || words < 8 || !aligned || data.readUInt16LE(pos + 12)) reject();
        const count = data.readUInt16LE(pos + 10);
        if (count < 1 || count > 4 || words * 2 < 14 + count) reject();
        painted = true;
      } else if (!modes.has(type)) reject();
      else if (type === 0x12e) aligned = words >= 4 && data.readUInt16LE(pos + 6) === 25;
      else if (type === 0x214) positioned = words === 5;
      else if (type === 0x209 && (words < 5 || (data.readUInt32LE(pos + 6) & 0xffffff) !== 0)) reject();
    });
  } catch (error) {
    if (error !== notGlyph) throw error;
    return;
  }
  if (!painted) return;
  const records: WmfTextRecord[] = [];
  inspectWmf(data, item => records.push(item));
  const run = records[0];
  if (records.length !== 1 || !run || run.font.canonicalSymbol || run.font.charset === GDI_CHARSET_SYMBOL
    || data.readInt16LE(run.fontOffset + 10) || data.readInt16LE(run.fontOffset + 12)
    || decodeGdiText(run.bytes, run.font.charset, run.font.faceName) !== text) return;
  return { text, provenance: { backend: 'wmf-mathml-glyph', offset, bytes: length, paintOffset: run.pos,
    font: run.font.faceName, charset: run.font.charset, encoded: run.bytes.toString('hex') } };
}
