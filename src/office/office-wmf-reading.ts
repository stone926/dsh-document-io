import { decodeGdiText, GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { decodeSymbol, isPuaCode } from '../font/symbol-maps.js';
import { inspectWmf, type WmfTextRecord } from './office-metafile-inspect.js';
import { visitWmf } from './office-metafile.js';
import { standardWmfFrame } from './office-metafile-wmf-frame.js';

const modes = new Set([0, 0x102, 0x103, 0x104, 0x106, 0x107, 0x108, 0x12e, 0x201, 0x209,
  0x20b, 0x20c, 0x231, 0x2fb, 0x12d, 0x1f0, 0x626]);
const invalid = Symbol();
const reject = (): never => { throw invalid; };

function chunk(data: Buffer, record: WmfTextRecord) {
  const { pos, fontOffset, font, bytes } = record;
  const x = data.readInt16LE(pos + 8), y = data.readInt16LE(pos + 6);
  const height = Math.abs(data.readInt16LE(fontOffset + 6));
  if (!height || data.readInt16LE(fontOffset + 10) || data.readInt16LE(fontOffset + 12)) reject();
  let text = '';
  if (font.canonicalSymbol || font.charset === GDI_CHARSET_SYMBOL) {
    for (const code of bytes) {
      const mapped = decodeSymbol(font.faceName, code.toString(16))[0];
      if (mapped === undefined) reject();
      text += mapped;
    }
  } else text = decodeGdiText(bytes, font.charset, font.faceName);
  if (!text || /[\u0000-\u001f\ufffd]/u.test(text) || [...text].some(ch => isPuaCode(ch.codePointAt(0)!))) reject();
  return { x, y, height, text, font: font.faceName, pos };
}

// A saved MathType preview is a source of positioned characters. Reject
// paths, clipped/glyph-index playback and multiple baselines at full size.
// Text records can be grouped by font rather than in visual reading order.
export function wmfEquationReading(data: Buffer) {
  try {
    if (data.length > 65536 || standardWmfFrame(data, reject).windowPhases !== 1) return;
    let count = 0, marker = false, aligned = false;
    visitWmf(data, 0, reject, (pos, type, words) => {
      if (type === 0xa32) {
        if (!aligned || words < 7 || data.readUInt16LE(pos + 12) || ++count > 256) reject();
      } else if (!modes.has(type)) reject();
      else if (type === 0x12e) aligned = words >= 4 && data.readUInt16LE(pos + 6) === 24;
      else if (type === 0x626) {
        if (words < 5 || data.readUInt16LE(pos + 6) !== 15) reject();
        const size = data.readUInt16LE(pos + 8);
        if (size + 10 > words * 2) reject();
        if (size >= 8 && data.toString('latin1', pos + 10, pos + 18) === 'MathType') marker = true;
      }
    });
    if (!marker) return;
    if (!count) return { text: '', scripts: false, runs: [], blank: true };
    const runs: ReturnType<typeof chunk>[] = [];
    inspectWmf(data, record => runs.push(chunk(data, record)));
    if (runs.length !== count) return;
    runs.sort((a, b) => a.x - b.x);
    const base = runs.reduce((a, b) => b.height > a.height ? b : a);
    let text = '', scripts = false;
    for (const [i, run] of runs.entries()) {
      if (i > 0 && runs[i - 1]!.x === run.x) return;
      if (run.y === base.y) text += run.text;
      else {
        const offset = (run.y - base.y) / base.height;
        if (!i || run.height >= base.height * 0.85 || Math.abs(offset) < 0.12 || Math.abs(offset) > 0.75) return;
        const tag = offset > 0 ? 'sub' : 'sup';
        scripts = true;
        const end = '</' + tag + '>';
        text = (text.endsWith(end) ? text.slice(0, -end.length) : text + '<' + tag + '>') + run.text + end;
      }
    }
    if (text.trim()) return { text, scripts, runs };
  } catch (error) {
    if (error !== invalid) throw error;
  }
}
