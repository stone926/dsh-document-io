import { cjkCharsetForFontName, decodeGdiText, GDI_CHARSET_ANSI, GDI_CHARSET_GB2312 } from '../font/font-charset.js';
import { inspectWmf, type WmfTextRecord } from './office-metafile-inspect.js';

// The length, character slot (with padding), y and x occupy four words.
export function characterPacket(data: Buffer, run: WmfTextRecord) {
  const { pos, fontOffset, bytes } = run;
  if (data.readUInt16LE(pos + 4) !== 0x0521 || data.readUInt32LE(pos) !== 7 || bytes.length > 2
    || data.readInt16LE(fontOffset + 10) || data.readInt16LE(fontOffset + 12)) return;
  const em = -data.readInt16LE(fontOffset + 6);
  if (em > 0) return { em, x: data.readInt16LE(pos + 12), y: data.readInt16LE(pos + 10) };
}

// Some older drawing programs paint one glyph per META_TEXTOUT, including
// two-byte Chinese glyphs under an ANSI face. Only recover this convention
// when the system font, byte boundaries and measured advances agree.
function doubleByteFonts(data: Buffer) {
  if (data.length > 512 * 1024 || !data.includes('System\0', 0, 'ascii')) return;
  const runs: WmfTextRecord[] = [];
  const { fonts, usedFonts, hasGlyphIndexText } = inspectWmf(data, run => {
    if (runs.length <= 2048) runs.push(run);
  });
  if (hasGlyphIndexText || runs.length > 2048 || !usedFonts.length
    || !fonts.some(f => !f.usedByText && f.faceName === 'System' && f.charset === GDI_CHARSET_GB2312)
    || fonts.some(f => f.charset !== GDI_CHARSET_ANSI && f.charset !== GDI_CHARSET_GB2312)
    || usedFonts.some(f => f.charset !== GDI_CHARSET_ANSI || f.canonicalSymbol || cjkCharsetForFontName(f.faceName) !== undefined)) return;
  const offsets = new Set<number>();
  let prior: { x: number; y: number; em: number; wide: boolean } | undefined;
  let narrowSteps = 0, fullSteps = 0, wideCount = 0;
  for (const run of runs) {
    const packet = characterPacket(data, run);
    if (!packet || packet.em < 8) return;
    const { x, y, em } = packet, { bytes, fontOffset } = run;
    const wide = bytes.length === 2;
    if (wide) {
      if (bytes[0]! < 0xa1 || bytes[0]! > 0xf7 || bytes[1]! < 0xa1 || bytes[1]! > 0xfe
        || !/^[\p{Script=Han}\u3000-\u303f\uff01-\uff5e①-⑳]$/u.test(decodeGdiText(bytes, GDI_CHARSET_GB2312))) return;
      offsets.add(fontOffset);
      wideCount++;
    } else if (bytes[0]! < 32 || bytes[0]! > 126) return;
    if (prior && prior.em === em && Math.abs(prior.y - y) <= em * .07) {
      const delta = (x - prior.x) / em;
      if (prior.wide && Math.abs(delta - 1) < .1) fullSteps++;
      if (!prior.wide && delta > .15 && delta < .95) narrowSteps++;
    }
    prior = { x, y, em, wide };
  }
  // Isolated annotations may have no following character to measure.
  const isolated = runs.length >= 12 && narrowSteps >= (wideCount === 1 ? 3 : 6);
  if (wideCount && (fullSteps >= 2 || fullSteps && narrowSteps || isolated)) return offsets;
}

export function displayWmf(data: Buffer) {
  const offsets = doubleByteFonts(data);
  if (!offsets) return data;
  const copy = Buffer.from(data);
  for (const offset of offsets) copy[offset + 19] = GDI_CHARSET_GB2312;
  return copy;
}
