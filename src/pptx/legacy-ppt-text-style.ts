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
  baseline?: number;
  rgb?: string;
  pp9rt?: number;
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

export interface PptParagraph {
  start: number;
  end: number;
  level: number;
  bullet?: boolean;
  character?: number;
  bulletFont?: number;
}

function paragraph(bytes: Buffer, offset: number, start: number, end: number, level: number) {
  if (offset + 4 > bytes.length) return;
  const mask = bytes.readUInt32LE(offset);
  const next = paragraphEnd(bytes, offset + 4, mask);
  if (next < 0 || next > bytes.length) return;
  let at = offset + 4;
  const props: PptParagraph = { start, end, level };
  if (mask & 15) {
    if (mask & 1) props.bullet = Boolean(bytes.readUInt16LE(at) & 1);
    at += 2;
  }
  if (mask & 0x80) { props.character = bytes.readUInt16LE(at); at += 2; }
  if (mask & 0x10) props.bulletFont = bytes.readUInt16LE(at);
  return { next, props };
}

function character(bytes: Buffer, offset: number) {
  if (offset + 4 > bytes.length) return;
  const mask = bytes.readUInt32LE(offset);
  if (mask & CF_EXTENSION) return;
  let at = offset + 4, fontFace: number | undefined, baseline: number | undefined;
  let pp9rt = 0;
  if (mask & CF_STYLE) {
    if (at + 2 > bytes.length) return;
    const style = bytes.readUInt16LE(at);
    if ((mask & 3) === 3) fontFace = style & 3;
    pp9rt = (style >>> 10) & 15;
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
  let rgb: string | undefined;
  if (mask & 0x00040000) {
    if (at + 4 > bytes.length) return;
    if (bytes[at + 3] === 0xfe) rgb = '#' + bytes.toString('hex', at, at + 3).toUpperCase();
    at += 4;
  }
  if (mask & 0x00080000) {
    if (at + 2 > bytes.length) return;
    baseline = bytes.readInt16LE(at);
    at += 2;
  }
  if (at <= bytes.length) return { next: at, fonts, fontFace, baseline, pp9rt, rgb };
}

export function readPptMasterLevels(bytes: Buffer, textType: number) {
  const levels = new Map<number, PptParagraph>();
  if (bytes.length < 2) return levels;
  const count = bytes.readUInt16LE(0);
  let at = 2;
  for (let n = 0; n < Math.min(count, 9); n++) {
    if (at + 2 > bytes.length) break;
    const level = textType >= 5 ? bytes.readUInt16LE(at) : n;
    if (textType >= 5) at += 2;
    const pf = paragraph(bytes, at, 0, 0, level);
    if (!pf) break;
    levels.set(level, pf.props);
    const cf = character(bytes, pf.next);
    if (!cf) break;
    at = cf.next;
  }
  return levels;
}

export function readPptTextRuns(
  bytes: Buffer, textLength: number, streamOffset: number, consumeRun: () => boolean, paragraphs?: PptParagraph[],
): PptTextRunEvidence[] | undefined {
  const lengthWithTerminator = textLength + 1;
  let at = 0, offset = 0;
  while (offset < lengthWithTerminator) {
    if (at + 10 > bytes.length || !consumeRun()) return;
    const count = runCount(bytes, at, lengthWithTerminator - offset);
    if (!count) return;
    const pf = paragraph(bytes, at + 6, offset, offset + count, bytes.readUInt16LE(at + 4));
    if (!pf) return;
    paragraphs?.push(pf.props);
    offset += count;
    at = pf.next;
  }
  const runs: PptTextRunEvidence[] = [];
  for (let start = 0; start < lengthWithTerminator;) {
    if (at + 8 > bytes.length || !consumeRun()) return;
    const count = runCount(bytes, at, lengthWithTerminator - start);
    const recordStart = at;
    const cf = character(bytes, at + 4);
    if (!cf || !count) return;
    const { fonts, fontFace, baseline, pp9rt, rgb } = cf;
    at = cf.next;
    const end = Math.min(textLength, start + count);
    if (start < end) runs.push({ start, end, recordOffset: streamOffset + recordStart, recordBytes: at - recordStart, fonts,
      ...(pp9rt && { pp9rt }), ...(baseline && { baseline }), ...(fontFace !== undefined && { fontFace }), ...(rgb && { rgb }) });
    start += count;
  }
  if (at === bytes.length) return runs;
}
