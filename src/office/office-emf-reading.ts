import { scriptText } from './office-scripts.js';
import { rowAccents, uniformRgb } from './office-row-colors.js';
import { inlineFormula } from './formula-reading.js';
import { groupMath } from './office-emf-math.js';
import { emfRecords, emfText, plusObjects, type EmfRecord } from './office-emf-records.js';
import type { OfficeBox } from './office-reading-order.js';
import type { OfficeImageCrop } from './office-image-crop.js';
import { separateIllustration, textFrame } from './office-emf-frame.js';
import { emfStroke, measuredParagraphs } from './office-emf-fractions.js';

type Equation = NonNullable<ReturnType<typeof groupMath>>;
export interface EmfReading {
  text: string;
  equations: Equation[];
  textOffsets: number[];
  illustrated?: true;
  rules?: number[];
  accentColors?: (string | undefined)[];
}
export interface EmfWord {
  x: number;
  right: number;
  y: number;
  height: number;
  value: string;
  pos: number;
  underline?: boolean;
  color?: string;
}

const state = new Set([9, 10, 13, 14, 18, 20, 22, 24, 25, 30, 33, 34, 37, 38, 39, 40, 48, 75, 82, 98]);
const plusState = new Set([0x4001, 0x4002, 0x4004, 0x401e, 0x4021, 0x4022, 0x4024, 0x402a, 0x4030]);
const groupMarker = (r: EmfRecord, kind: number) => r.type === 70 && r.raw.length >= 20
  && r.raw.readUInt32LE(12) === 0x43494447 && r.raw.readUInt32LE(16) === kind;
const box = (raw: Buffer, start: number): OfficeBox => [raw.readInt32LE(start), raw.readInt32LE(start + 4),
  raw.readInt32LE(start + 8), raw.readInt32LE(start + 12)];

function word(data: Buffer, record: EmfRecord): EmfWord | undefined {
  const { raw, font, pos } = record;
  const value = emfText(record);
  if (!value || !font || data.readInt32LE(font.offset + 20) || data.readInt32LE(font.offset + 24)) return;
  const height = Math.abs(data.readInt32LE(font.offset + 12));
  const x = raw.readInt32LE(36), y = raw.readInt32LE(40), dx = raw.readUInt32LE(72);
  if (!height || height > 1e5 || dx < 76 || dx + value.length * 4 > raw.length) return;
  let right = x;
  for (let i = 0; i < value.length; i++) {
    const delta = raw.readInt32LE(dx + i * 4);
    if (delta < 0 || delta > height * 40) return;
    right += delta;
  }
  if (raw.readUInt32LE(52) === 4 && value.trim()) {
    const [l, t, r, b] = box(raw, 56);
    if (x < l - 2 || right > r + 2 || y <= t || y > b) return;
  }
  return { value: scriptText(value), pos, height, x, y, right };
}

// A smaller, offset run touching a word in the same type of text plane
// occupies a script slot. Keep its own source offset for the evidence.
function scriptRows(words: EmfWord[]) {
  const merged: EmfWord[] = [];
  for (let i = 0; i < words.length; i++) {
    let item = words[i]!;
    const base = merged.at(-1);
    const next = words[i + 1];
    if (base && next && item.height < base.height && item.height === next.height && /^[+＋−－-]$/u.test(item.value)
      && /^\d+$/u.test(next.value) && Math.abs(next.y - item.y) <= .1 * item.height && Math.abs(next.x - item.right) <= .1 * item.height) {
      item = { ...item, color: uniformRgb([item.color, next.color]), y: next.y, right: next.right, value: item.value + next.value };
      i++;
    }
    if (base && item.height <= base.height * .8 && item.height >= base.height * .5
      && /^(?:[a-zA-Z\d]+|[+＋−－-]\d+)$/u.test(item.value) && /[\da-zA-Z\p{Script=Greek}]$/u.test(base.value)
      && Math.abs(item.x - base.right) <= .12 * base.height && Math.abs(item.y - base.y) >= base.height * .075
      && Math.abs(item.y - base.y) < base.height * .55) {
      const tag = item.y > base.y ? 'sub' : 'sup';
      merged[merged.length - 1] = { ...base, color: uniformRgb([base.color, item.color]), right: item.right,
        value: base.value + scriptText(item.value, tag) };
    } else merged.push(item);
  }
  return merged;
}

function joined(words: EmfWord[], equations: Equation[], width: number, frame: NonNullable<ReturnType<typeof textFrame>>) {
  const rows = new Map<number, EmfWord[]>();
  const spaces = new Set<number>();
  for (const word of scriptRows(words)) {
    if (!word.value.trim() && !word.underline) { spaces.add(word.y); continue; }
    const y = [...rows].find(([baseline, r]) => Math.abs(baseline - word.y) < .06 * word.height
      && Math.abs(r[0]!.height - word.height) <= word.height * .1)?.[0] ?? word.y;
    const row = rows.get(y) ?? [];
    row.push(word);
    rows.set(y, row);
    if (rows.size > 64) return;
  }
  const sorted = [...rows].sort(([a], [b]) => a - b);
  if (sorted.some(([y, items], i) => i && y - sorted[i - 1]![0] < items[0]!.height * .55)) return;
  // A formula can be much taller than the prose. Require one actual
  // text baseline in its frame, then check the horizontal fit as well.
  for (const { bounds: [x, top, right, bottom], formula, offset } of equations) {
    const inBox = (at: number) => at >= top && at <= bottom;
    const visible = [...rows.keys()].filter(inBox);
    const [y, extra] = visible.length ? visible : [...spaces].filter(inBox);
    if (y === undefined || extra !== undefined) return;
    if (!rows.has(y)) rows.set(y, []);
    rows.get(y)!.push({ value: inlineFormula(formula), x, right, y, height: bottom - top, pos: offset });
  }
  const lines: string[] = [], colors: (string | undefined)[] = [];
  let total = 0, filled = false;
  for (const [y, row] of [...rows].sort(([a], [b]) => a - b)) {
    row.sort((a, b) => a.x - b.x);
    const chunks: string[] = [];
    let last: EmfWord | undefined;
    for (const item of row) {
      const gap = last ? item.x - last.right : 0;
      const em = last ? Math.min(last.height, item.height) : item.height;
      const inset = /^[（(，。、]/u.test(item.value) ? .25 : .08;
      if (gap < -Math.max(3, inset * em)) return;
      if (gap > em * 1.6) chunks.push('    ');
      else if (gap > em * .18) chunks.push(' ');
      chunks.push(item.underline ? '____' : item.value.replace(/\s+/gu, ' '));
      last = item;
    }
    const line = chunks.join('').trim().replace(/ +(?=[，。！？；、])/gu, '');
    const afterWord = /\p{Script=Han}$/u.test(lines.at(-1) ?? '');
    const closing = afterWord && (/^\$[^$]+\$[。．.]$/u.test(line)
      || frame.illustrated && /^\p{Script=Han}/u.test(line) && row[0]!.x >= .04 * width);
    const color = uniformRgb(row.map(item => item.color));
    if ((filled || closing) && row[0]!.x < .18 * width && !/^[（(][A-Za-z\dⅰ-ⅹ]+[）)]|^[①-⑳]|^[A-Z][.．、]/u.test(line)
      && !/[。！？；：]$/u.test(lines.at(-1)!)) {
      lines[lines.length - 1] += line;
      colors[colors.length - 1] = uniformRgb([colors.at(-1), color]);
    } else if (line) { lines.push(line); colors.push(color); }
    const margin = frame.rightMargin(y, last!.height);
    filled = last!.right >= margin * .87 && !line.includes('    ');
    if ((total += line.length) > 8192) return;
  }
  const accentColors = rowAccents(colors);
  if (lines.length) return { text: lines.join('\n'), ...(accentColors.some(Boolean) && { accentColors }) };
}

// Copied document paragraphs use the EMF text plane, punctuated by
// EMR_COMMENT_BEGINGROUP blocks with their own device settings. Both
// renderings of a block contribute exactly one inline equation.
export function emfParagraphs(data: Buffer, source: 'original' | 'normalized' = 'original', crop?: OfficeImageCrop): EmfReading | undefined {
  const records = emfRecords(data);
  if (!records) return;
  const illustration = separateIllustration(records);
  const count = illustration?.until ?? records.length;
  const equations: Equation[] = [], words: EmfWord[] = [];
  const strokes = [];
  const stack: { baseline: boolean; color?: string }[] = [];
  let baseline = false, width = 0, height = 0;
  let color: string | undefined;
  let frame: ReturnType<typeof textFrame>;
  for (let i = 0; i < count; i++) {
    const record = records[i]!, { raw, type } = record;
    if (groupMarker(record, 2)) {
      if (!frame || raw.length < 40 || equations.length >= 64) return;
      const bounds = box(raw, 20), start = i + 1;
      if (bounds[0] >= bounds[2] || bounds[1] >= bounds[3]) return;
      while (++i < count && !groupMarker(records[i]!, 3)) {
        if (groupMarker(records[i]!, 2)) return;
      }
      if (i === count) return;
      const visibility = frame.clip(bounds);
      if (visibility === 'partial') return;
      if (visibility === 'outside') continue;
      const equation = groupMath(records.slice(start, i), bounds, source);
      if (!equation) return;
      equations.push(equation);
    } else if (type === 70) {
      if (raw.readUInt32LE(12) !== 0x2b464d45) return;
      for (const plus of plusObjects(record)) if (!plusState.has(plus.type)) return;
    } else if (type === 84) {
      if (!frame || !baseline || words.length >= 1024) return;
      const part = word(data, record);
      if (!part) return;
      part.color = color;
      if (part.value.trim()) {
        const visibility = frame.clip(box(raw, 8));
        if (visibility === 'partial') return;
        if (visibility === 'outside') continue;
      } else if (crop && frame.clip(box(raw, 8)) === 'outside') continue;
      words.push(part);
    } else if (type === 27) {
      const stroke = emfStroke(records, i);
      if (!stroke || crop) return;
      strokes.push(stroke);
      i += stroke.points.length - 1;
    } else if (type === 76 && raw.length === 100 && !raw.readUInt32LE(92) && !raw.readUInt32LE(96)) {
      const rop = raw.readUInt32LE(40);
      if (rop === 0xaa0029) continue; // destination copy
      if (rop !== 0xf00021) return;
      const x = raw.readInt32LE(24), y = raw.readInt32LE(28), w = raw.readInt32LE(32), h = raw.readInt32LE(36);
      const [blank, extra] = words.filter(t => !t.value.trim() && Math.abs(t.x - x) <= 2 && Math.abs(t.right - x - w) <= 2
        && y > t.y && y < t.y + .35 * t.height && h > 0 && h < .12 * t.height && w >= t.height);
      if (!blank || extra || blank.underline) return;
      blank.underline = true;
    } else if (!state.has(type)) return;
    else if (type === 30 && (raw.length !== 24 || raw.readInt32LE(8) > 0 || raw.readInt32LE(12) > 0
      || raw.readInt32LE(16) < width || raw.readInt32LE(20) < height)) return;
    else if (type === 10 && (raw.length !== 16 || raw.readInt32LE(8) || raw.readInt32LE(12))) return;
    else if (type === 9) {
      if (raw.length !== 16 || width || words.length || equations.length) return;
      width = raw.readInt32LE(8);
      height = raw.readInt32LE(12);
      frame = textFrame(width, height, crop, illustration);
    } else if (type === 22) baseline = raw.length >= 12 && raw.readUInt32LE(8) === 24;
    else if (type === 24) {
      color = raw.length === 12 && (raw[11] === 0 || raw[11] === 2) ? '#' + raw.toString('hex', 8, 11).toUpperCase() : undefined;
    } else if (type === 33) stack.push({ baseline, color });
    else if (type === 34) {
      if (raw.length < 12 || raw.readInt32LE(8) !== -1 || !stack.length) return;
      ({ baseline, color } = stack.pop()!);
    }
  }
  if (!frame || stack.length || !words.length) return;
  if (strokes.length) {
    if (equations.length || frame.illustrated) return;
    const layout = measuredParagraphs(scriptRows(words), strokes);
    if (layout) return { ...layout, equations, textOffsets: words.map(w => w.pos), illustrated: true };
    return;
  }
  const value = joined(words, equations, width, frame);
  if (value) return { ...value, equations, textOffsets: words.map(w => w.pos), ...(frame.illustrated && { illustrated: true }) };
}
