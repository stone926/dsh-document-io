import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';

export interface FlowLine {
  sourceLine: number;
  bbox?: PdfiumBox;
  fontSize: number;
  baseline?: { low: number; high: number };
  incompleteGeometry?: boolean;
}

type PositionedLine<T> = T & { bbox: PdfiumBox };
type HorizontalLine<T> = PositionedLine<T> & { baseline: NonNullable<FlowLine['baseline']> };

export function isHorizontal<T extends FlowLine>(line: T): line is HorizontalLine<T> {
  return Boolean(line.bbox && line.baseline && !line.incompleteGeometry && line.fontSize > 0
    && line.baseline.high - line.baseline.low <= line.fontSize * 0.15);
}

export function groupRows<T extends PositionedLine<FlowLine>>(positioned: readonly T[]): T[][] {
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

const scoreRow = /^\s*(?:No\.\s*)?(\d{1,3})[.)]?\s+\((\d{1,4})\)\s*$/iu;
const scoreHeader = /^\s*(?:Questions?|Items?)\s*\((?:pts\.?|points)\)\s+Score\s*$/iu;
const scoreTotal = /^\s*Total\s*\((\d{1,5})\)\s*$/iu;

const prompt = /^\s*(?:(?:question|problem|exercise|task)\s+\d+[.:)]?|第\s*\d+\s*题[.：:]?)\s*$/iu;
const fillIn = /^\s*[\p{L}\p{N} ]+[:：]\s*_{3,}/u;

// Forms can paint a label after the prose and diagram it introduces. Move only
// independently anchored labels; diagram runs stay in their original order.
export function detachedFormOrder<T extends FlowLine & { text: string }>(native: T[], positioned: PositionedLine<T>[]) {
  if (native.length !== positioned.length || !native.some(line => prompt.test(line.text))) return;
  const rows = groupRows(positioned);
  const indices = new Map(native.map((line, index) => [line, index]));
  const before = new Map<T, T>(), after = new Map<T, T>();
  for (const [index, row] of rows.entries()) {
    const label = row[0]!;
    if (row.length !== 1 || !prompt.test(label.text) || !isHorizontal(label)) continue;
    const adjacent = rows[index + 1]?.filter(line => line.bbox[0] < label.bbox[2] && line.bbox[2] > label.bbox[0]);
    const prose = adjacent?.[0];
    if (!prose || adjacent.length !== 1 || !isHorizontal(prose) || indices.get(label)! <= indices.get(prose)!) continue;
    const em = prose.fontSize;
    if (Math.abs(label.bbox[0] - prose.bbox[0]) > em * .5 || prose.bbox[1] - label.bbox[3] > em * 1.5
      || prose.bbox[2] - prose.bbox[0] < 8 * em || Math.abs(label.fontSize - em) > em * .25
      || !/\p{L}{3}/u.test(prose.text) || prompt.test(prose.text)) continue;
    before.set(prose, label);
  }
  if (!before.size) return;
  for (const row of rows) {
    if (row.length !== 2) continue;
    const [title, field] = [...row].sort((a, b) => a.bbox[0] - b.bbox[0]);
    if (!title || !field || !isHorizontal(title) || !isHorizontal(field) || !fillIn.test(field.text)
      || title.bbox[2] >= field.bbox[0] || indices.get(field)! <= indices.get(title)! + 1
      || Math.abs(title.fontSize - field.fontSize) > title.fontSize * .15
      || Math.abs(title.baseline.low - field.baseline.low) > title.fontSize * .15) continue;
    after.set(title, field);
  }
  const moved = new Set([...before.values(), ...after.values()]);
  const ordered: T[] = [];
  for (const line of native) {
    if (moved.has(line)) continue;
    const heading = before.get(line), field = after.get(line);
    if (heading) ordered.push(heading);
    ordered.push(line);
    if (field) ordered.push(field);
  }
  if (ordered.length === native.length) return { ordered, moved };
}

export function scoringFormOrder<T extends { text: string } & FlowLine>(native: T[], positioned: PositionedLine<T>[],
  rules: readonly PdfiumBox[] | undefined) {
  if (!rules?.length || native.length !== positioned.length || !positioned.every(isHorizontal)) return;
  const headers = positioned.filter(line => scoreHeader.test(line.text));
  const totals = positioned.filter(line => scoreTotal.test(line.text));
  if (headers.length !== 1 || totals.length !== 1) return;
  const header = headers[0]!, total = totals[0]!;
  const scores = positioned.flatMap(line => {
    const matches = scoreRow.exec(line.text);
    if (!matches || line.bbox[1] <= header.bbox[3] || line.bbox[3] >= total.bbox[1]
      || Math.abs(line.bbox[0] - total.bbox[0]) > total.fontSize) return [];
    return [{ line, number: Number(matches[1]), points: Number(matches[2]) }];
  });
  if (scores.length < 3 || scores.some(({ number }, i) => number !== i + 1)
    || scores.reduce((sum, score) => sum + score.points, 0) !== Number(scoreTotal.exec(total.text)![1])) return;

  const ruleCount = scores.filter(({ line }) => rules.some(rule =>
    rule[0] > line.bbox[2] + 0.5 * line.fontSize && rule[2] <= header.bbox[2] + 2 * line.fontSize
    && rule[2] - rule[0] >= 2 * line.fontSize && Math.abs(rule[1] - line.bbox[3]) <= 0.5 * line.fontSize)).length;
  if (ruleCount < scores.length - 1) return;
  const form = [header, ...scores.map(score => score.line), total];
  const formLines = new Set(form);
  const other = positioned.filter(line => !formLines.has(line));
  if (other.some(line => line.bbox[1] < total.bbox[3] && line.bbox[3] > header.bbox[1]
    && line.bbox[0] < header.bbox[2] + 2 * header.fontSize)) return;
  const after = other.findIndex(line => line.bbox[1] >= total.bbox[3]);
  const split = after < 0 ? other.length : after;
  return { ordered: [...other.slice(0, split), ...form, ...other.slice(split)], form: formLines };
}

// Input is in vertical order. Reject a second viable gutter, overlapping
// rows in either column, and side-by-side groups without a common body band.
function columnSplit<T extends FlowLine>(rows: PositionedLine<T>[], width: number, em: number) {
  const horizontal = [...rows].sort((a, b) => a.bbox[0] - b.bbox[0]);
  let end = -Infinity;
  let gutter: [number, number] | undefined;
  for (let i = 0; i < horizontal.length; i++) {
    const [left, , right] = horizontal[i]!.bbox;
    if (i >= 3 && i <= horizontal.length - 3 && left - end >= Math.max(10, .55 * em)
      && end >= .2 * width && left <= .8 * width) {
      if (gutter) return;
      gutter = [end, left];
    }
    end = Math.max(end, right);
  }
  if (!gutter) return;
  const split = gutter[0];
  const left = rows.filter(row => row.bbox[2] <= split);
  const right = rows.filter(row => row.bbox[0] > split);
  const valid = (column: PositionedLine<T>[]) => column.some(row => row.bbox[2] - row.bbox[0] >= 2 * em)
    && column.every((row, index) => index === 0 || row.bbox[1] >= column[index - 1]!.bbox[3] - .25 * em);
  if (!valid(left) || !valid(right)) return;
  const top = Math.max(left[0]!.bbox[1], right[0]!.bbox[1]);
  const bottom = Math.min(left.at(-1)!.bbox[3], right.at(-1)!.bbox[3]);
  if (bottom - top < 2 * em) return;
  return { left, right, gutter };
}

export function heuristicTwoColumnOrder<T extends FlowLine>(
  native: T[], positioned: PositionedLine<T>[], pageWidth: number, pageHeight: number,
): { ordered: T[]; gutter: [number, number] } | undefined {
  if (native.length !== positioned.length || positioned.length < 6 || !positioned.every(isHorizontal)) return;
  const sizes = positioned.map(line => line.fontSize).sort((a, b) => a - b);
  const em = sizes[Math.floor(sizes.length / 2)]!;
  for (const count of [1, 2, 3, 0]) {
    if (positioned.length - count < 6) continue;
    const banner = positioned.slice(0, count);
    const rest = positioned.slice(count);
    if (count) {
      const bottom = Math.max(...banner.map(line => line.bbox[3]));
      if (bottom > pageHeight * .22 || rest[0]!.bbox[1] - bottom < .8 * em) continue;
    }
    const split = columnSplit(rest, pageWidth, em);
    if (!split) continue;
    if (count && !banner.some(line => line.fontSize >= 1.2 * em
      || (line.bbox[0] < split.gutter[0] && line.bbox[2] > split.gutter[1]))) continue;
    const ordered = [...banner, ...split.left, ...split.right];
    if (ordered.some((line, index) => line !== native[index])) return { ordered, gutter: split.gutter };
    return;
  }
}
