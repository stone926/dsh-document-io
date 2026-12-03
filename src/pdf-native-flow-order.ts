import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';

interface FlowLine {
  sourceLine: number;
  bbox?: PdfiumBox;
  fontSize: number;
  baseline?: { low: number; high: number };
  incompleteGeometry?: boolean;
}

type PositionedLine<T> = T & { bbox: PdfiumBox };
type HorizontalLine<T> = PositionedLine<T> & { baseline: NonNullable<FlowLine['baseline']> };

function isHorizontal<T extends FlowLine>(line: T): line is HorizontalLine<T> {
  return Boolean(line.bbox && line.baseline && !line.incompleteGeometry && line.fontSize > 0
    && line.baseline.high - line.baseline.low <= line.fontSize * 0.15);
}

function groupRows<T extends PositionedLine<FlowLine>>(positioned: readonly T[]): T[][] {
  const visualRows: T[][] = [];
  let bottom = -Infinity;
  for (const line of positioned) {
    if (line.bbox[1] >= bottom) {
      visualRows.push([line]);
      bottom = line.bbox[3];
    } else {
      visualRows.at(-1)!.push(line);
      bottom = Math.max(bottom, line.bbox[3]);
    }
  }
  return visualRows;
}

export function horizontalFlowOrder<T extends FlowLine>(native: T[], positioned: PositionedLine<T>[]): T[] | undefined {
  if (native.length < 3 || !native.every(isHorizontal) || !positioned.every(isHorizontal)) return;
  if (!native.some((line, i) => i > 0 && line.bbox[3] < native[i - 1]!.bbox[1])) return;

  const positions = new Map(native.map((line, i) => [line.sourceLine, i]));
  const visualRows = groupRows(positioned);

  if (visualRows.length < 3) return;
  let previousSpan: { left: number; right: number } | undefined;
  for (const row of visualRows) {
    row.sort((left, right) => left.bbox[0] - right.bbox[0]);
    const first = row[0]!, last = row.at(-1)!;
    const span = { left: first.bbox[0], right: last.bbox[2] };
    if (previousSpan && (span.left >= previousSpan.right || span.right <= previousSpan.left)) return;
    previousSpan = span;
    for (let i = 1; i < row.length; i++) {
      const previous = row[i - 1]!, current = row[i]!;
      const em = Math.min(previous.fontSize, current.fontSize);
      const gap = current.bbox[0] - previous.bbox[2];
      if (positions.get(current.sourceLine) !== positions.get(previous.sourceLine)! + 1 || gap < 0 || gap > em * 1.75
        || Math.max(first.baseline.high, current.baseline.high) - Math.min(first.baseline.low, current.baseline.low) > em * 0.15) return;
    }
  }
  return visualRows.flat();
}

type ListLine = PositionedLine<FlowLine & { text: string }>;
const numeral = /^([1-9]\d?)$/u;
const withLabel = /^([1-9]\d?) +\p{Script=Han}/u;

function rowAnchor(row: readonly ListLine[], glyphs: (sourceLine: number) => readonly PdfiumCharacter[] | undefined) {
  const [first, second] = row;
  if (!first) return;
  if (row.length === 1) {
    const match = withLabel.exec(first.text);
    if (!match || first.incompleteGeometry || !first.baseline || first.baseline.high - first.baseline.low > first.fontSize * 0.25) return;
    const count = match[1]!.length;
    const ink = glyphs(first.sourceLine)?.filter(glyph => !/^\s+$/u.test(glyph.text));
    const marker = ink?.slice(0, count), label = ink?.[count];
    if (!marker || !label?.bbox || label.generated || label.unicodeMapError || !/^\p{Script=Han}/u.test(label.text)
      || marker.map(glyph => glyph.text).join('') !== match[1]
      || marker.some(glyph => !glyph.bbox || glyph.generated || glyph.unicodeMapError || glyph.bbox[2] >= label.bbox![0])) return;
    return { number: Number(match[1]), marker: marker[0]!.bbox![0], label: label.bbox[0], em: marker[0]!.fontSize };
  }
  if (row.length !== 2 || !second || !isHorizontal(first) || !isHorizontal(second)) return;
  const number = numeral.exec(first.text);
  if (!number || !/^\p{Script=Han}/u.test(second.text) || first.bbox[2] >= second.bbox[0]
    || first.bbox[1] < second.bbox[1] || first.bbox[3] > second.bbox[3]) return;
  return { number: Number(number[1]), marker: first.bbox[0], label: second.bbox[0], em: first.fontSize };
}

export function numberedFlowOrder<T extends { text: string } & FlowLine>(native: T[], positioned: PositionedLine<T>[],
  glyphs: (sourceLine: number) => readonly PdfiumCharacter[] | undefined): T[] | undefined {
  if (native.length !== positioned.length || !native.some(line => numeral.test(line.text))) return;
  const rows = groupRows(positioned);
  for (const row of rows) row.sort((left, right) => left.bbox[0] - right.bbox[0]);
  const first = rows[0]?.[0];
  const start = rows[0]?.length === 1 && first && !withLabel.test(first.text) && !numeral.test(first.text) ? 1 : 0;
  const listRows = rows.slice(start);
  const intact = listRows.filter(row => row.length === 1).length;
  if (intact < 2 || intact === listRows.length) return;
  const anchors = listRows.map(row => rowAnchor(row, glyphs));
  const initial = anchors[0];
  if (!initial || anchors.some((entry, index) => !entry || entry.number !== index + 1 || entry.em <= 0
    || Math.abs(entry.marker - initial.marker) > initial.em * 0.4 || Math.abs(entry.label - initial.label) > initial.em * 0.4)) return;
  const ordered = rows.flat();
  return ordered.some((line, index) => line !== native[index]) ? ordered : undefined;
}
