import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { groupRows, isHorizontal, type FlowLine } from './pdf-native-flow-order.js';
import { charactersBySourceLine } from './pdf-native-inline-styles.js';

export const PDF_NUMBER_JOIN_RULE = 'align-printed-line-number';
export const printedNumber = /^\d{1,6}$/u;
export interface NumberedRow { content: number; gap: string }

const monospace = /(?:mono|courier|consolas|lucidaconsole|menlo|fixedsys|inconsolata)/iu;
const code = /(?:[;{}]\s*$|^\s*(?:\/\/|\/\*|#(?:define|include)\b))/u;
type Line = FlowLine & { text: string; bbox: PdfiumBox };

// Numbers and program text can be drawn in separate passes. Require a
// complete row partition, including number-only rows at blank lines.
export function printedLineOrder<T extends FlowLine & { text: string }>(native: T[], positioned: (T & Line)[],
  text: string, characters: readonly PdfiumCharacter[]) {
  if (native.length !== positioned.length || native.length < 10 || !native.some(line => code.test(line.text))
      || native.filter(line => printedNumber.test(line.text)).length < 6 || !native.every(isHorizontal)) return;
  const rows = groupRows(positioned);
  for (const row of rows) {
    if (row.length > 2) return;
    if (row.length === 2) row.sort((a, b) => a.bbox[0] - b.bbox[0]);
  }
  const glyphs = charactersBySourceLine(text, characters);
  const pairs = new Map<number, NumberedRow>();
  const marked = new Set<number>();
  let codeColumn = false;
  for (let start = 0; start < rows.length;) {
    const row = rows[start]!;
    const head = row[0]!;
    const size = head.fontSize, face = glyphs.get(head.sourceLine)?.[0]?.fontName;
    if (!printedNumber.test(head.text) || !face || !monospace.test(face)) {
      if (row.length !== 1) return;
      start++;
      continue;
    }
    const initial = Number(head.text);
    const run: { label: Line; body: Line }[] = [];
    const pitches: number[] = [];
    let end = start, pitchY = 0, codeRows = 0, left = Infinity;
    for (; end < rows.length; end++) {
      const next = rows[end]!;
      const [label, body] = next;
      if (!label || !printedNumber.test(label.text) || Number(label.text) !== initial + end - start) break;
      if (label.sourceLine !== head.sourceLine + end - start || Math.abs(label.bbox[2] - head.bbox[2]) > size * .12
        || Math.abs(label.fontSize - size) > size * .05) return;
      if (end > start) {
        const distance = rows[end - 1]![0]!.baseline!.low - label.baseline!.low;
        if (end === start + 1) pitchY = distance;
        if (pitchY < size * .9 || pitchY > size * 3 || Math.abs(distance - pitchY) > size * .08) return;
      }
      const digits = glyphs.get(label.sourceLine);
      if (!digits || digits.length !== label.text.length || digits.some(glyph => glyph.generated || glyph.unicodeMapError
        || glyph.fontName !== face || glyph.glyphFinding || !glyph.bbox)) return;
      for (let i = 1; i < digits.length; i++) pitches.push(digits[i]!.bbox![0] - digits[i - 1]!.bbox![0]);
      marked.add(label.sourceLine);
      if (!body) continue;
      const first = glyphs.get(body.sourceLine)?.find(glyph => glyph.text.trim());
      const gap = body.bbox[0] - label.bbox[2];
      if (first?.fontName !== face || Math.abs(first.fontSize - size) > size * .05 || gap < size * .3 || gap > size * 12
        || Math.max(body.baseline!.high, label.baseline!.high) - Math.min(body.baseline!.low, label.baseline!.low) > size * .08
        || run.length && body.sourceLine !== run.at(-1)!.body.sourceLine + 1) return;
      left = Math.min(left, body.bbox[0]);
      if (code.test(body.text)) codeRows++;
      run.push({ label, body });
    }
    if (end - start < 5 || run.length < (end - start) * 2 / 3) return;
    if (codeRows >= 2) codeColumn = true;
    const width = rows[end - 1]![0]!.text.length;
    const advance = pitches.length >= 3 ? pitches.sort((a, b) => a - b)[Math.floor(pitches.length / 2)]! : 0;
    for (const { label, body } of run) {
      const columns = advance >= size * .35 && advance <= size ? (body.bbox[0] - left) / advance : 0;
      const indent = Math.abs(columns - Math.round(columns)) <= .25 ? Math.round(columns) : 0;
      const existing = /^ */u.exec(body.text)![0].length;
      const spaces = Math.max(1, width - label.text.length + 1 + indent - existing);
      if (spaces > 48) return;
      pairs.set(label.sourceLine, { content: body.sourceLine, gap: ' '.repeat(spaces) });
      marked.add(body.sourceLine);
    }
    start = end;
  }
  if (marked.size < native.length / 2 || !codeColumn) return;
  return { ordered: rows.flat(), pairs, marked };
}
