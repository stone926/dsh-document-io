const CF_STYLE = 0x3eb7;
const CF_EXTENSION = 0x07100000;
const PF_WRAP = 0x000e0000;
const PF_EXTENSION = 0x03800000;
const FONT_FIELDS = [
  ['fontRef', 0x00010000],
  ['oldEAFontRef', 0x00200000],
  ['ansiFontRef', 0x00400000],
  ['symbolFontRef', 0x00800000],
] as const;

export type PptFontRefs = Partial<Record<typeof FONT_FIELDS[number][0], number>>;

export interface PptTextRunEvidence {
  start: number;
  end: number;
  recordOffset: number;
  recordBytes: number;
  fonts: PptFontRefs;
  fontFace?: number;
}

function paragraphEnd(bytes: Buffer, at: number, mask: number): number {
  if (mask & PF_EXTENSION) return -1;
  if (mask & 0xf) at += 2;
  for (const field of [0x80, 0x10, 0x40]) if (mask & field) at += 2;
  if (mask & 0x20) at += 4;
  for (const field of [0x800, 0x1000, 0x2000, 0x4000, 0x100, 0x400, 0x8000]) if (mask & field) at += 2;
  if (mask & 0x100000) {
    if (at + 2 > bytes.length) return -1;
    at += 2 + 4 * bytes.readUInt16LE(at);
  }
  for (const field of [0x10000, PF_WRAP, 0x200000]) if (mask & field) at += 2;
  return at;
}

function runCount(bytes: Buffer, offset: number, remaining: number): number {
  const count = bytes.readUInt32LE(offset);
  return count > 0 && count <= remaining ? count : 0;
}

export function readPptTextRuns(
  bytes: Buffer, textLength: number, streamOffset: number, consumeRun: () => boolean,
): PptTextRunEvidence[] | undefined {
  const lengthWithTerminator = textLength + 1;
  let at = 0, offset = 0;
  while (offset < lengthWithTerminator) {
    if (at + 10 > bytes.length || !consumeRun()) return;
    const count = runCount(bytes, at, lengthWithTerminator - offset);
    if (!count) return;
    offset += count;
    at = paragraphEnd(bytes, at + 10, bytes.readUInt32LE(at + 6));
    if (at < 0) return;
  }
  const runs: PptTextRunEvidence[] = [];
  for (let start = 0; start < lengthWithTerminator;) {
    if (at + 8 > bytes.length || !consumeRun()) return;
    const count = runCount(bytes, at, lengthWithTerminator - start);
    const mask = bytes.readUInt32LE(at + 4);
    if (!count || mask & CF_EXTENSION) return;
    const recordStart = at;
    at += 8;
    let fontFace: number | undefined;
    if (mask & CF_STYLE) {
      if (at + 2 > bytes.length) return;
      if ((mask & 3) === 3) fontFace = bytes.readUInt16LE(at) & 3;
      at += 2;
    }
    const fonts: PptFontRefs = {};
    for (const [field, flag] of FONT_FIELDS) {
      if (!(mask & flag)) continue;
      if (at + 2 > bytes.length) return;
      fonts[field] = bytes.readUInt16LE(at);
      at += 2;
    }
    if (mask & 0x00020000) at += 2;
    if (mask & 0x00040000) at += 4;
    if (mask & 0x00080000) at += 2;
    if (at > bytes.length) return;
    const end = Math.min(textLength, start + count);
    if (start < end) runs.push({ start, end, recordOffset: streamOffset + recordStart, recordBytes: at - recordStart, fonts,
      ...(fontFace !== undefined && { fontFace }) });
    start += count;
  }
  if (at === bytes.length) return runs;
}
