import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { escapePdfControls } from './pdf-native-diagnostics.js';
import { expandPdfTabs, pdfWhitespaceOnly } from './pdf-native-source.js';
import { isPua } from './symbol-maps.js';

const tolerance = 0.25;
const maxGridCells = 4096;
type Segment = [sourceLine: number, start: number, end: number];
export type PdfTableCells = Segment[][];
export interface PdfTableRow { bbox: PdfiumBox; sourceLineRange: [number, number]; cells: PdfTableCells }

interface Grid { x: number[]; y: number[]; bbox: PdfiumBox }
interface Rule { coordinate: number; start: number; end: number; box: PdfiumBox }

function near(a: number, b: number): boolean {
  return Math.abs(a - b) <= tolerance;
}

function edges(rules: Rule[]): number[] {
  const sorted = rules.map(rule => rule.coordinate).sort((a, b) => a - b);
  return sorted.filter((point, index) => index === 0 || !near(point, sorted[index - 1]!));
}

function overlaps(a: PdfiumBox, b: PdfiumBox): boolean {
  return a[0] < b[2] && a[2] > b[0] && a[1] < b[3] && a[3] > b[1];
}

function findGrid(boxes: readonly PdfiumBox[]): Grid | undefined {
  if (boxes.length < 7) return;
  const horizontal: Rule[] = [], vertical: Rule[] = [];
  for (const box of boxes) {
    const [left, top, right, bottom] = box;
    if (right - left > bottom - top) horizontal.push({ coordinate: (top + bottom) / 2, start: left, end: right, box });
    else vertical.push({ coordinate: (left + right) / 2, start: top, end: bottom, box });
  }
  const groups: Rule[][] = [];
  for (const rule of horizontal) {
    const group = groups.find(([first]) => near(first!.start, rule.start) && near(first!.end, rule.end));
    if (group) group.push(rule);
    else groups.push([rule]);
  }
  let grid: Grid | undefined;
  for (const group of groups) {
    if (group.length < 4) continue;
    const y = edges(group), top = y[0]!, bottom = y.at(-1)!;
    if (y.length < 4 || y.length > 257) continue;
    const { start, end } = group[0]!;
    const posts = vertical.filter(rule => near(rule.coordinate, start) || near(rule.coordinate, end)
      || rule.coordinate > start && rule.coordinate < end)
      .filter(rule => rule.start <= top + tolerance && rule.end >= bottom - tolerance
        && top - rule.start <= 2 && rule.end - bottom <= 2);
    const x = edges(posts), left = x[0]!, right = x.at(-1)!;
    if (x.length < 3 || x.length > 49 || (x.length - 1) * (y.length - 1) > maxGridCells
      || Math.abs(start - left) > 1 || Math.abs(end - right) > 1
      || [x, y].some(points => points.some((point, index) => index > 0 && point - points[index - 1]! < 4))) continue;
    const bbox: PdfiumBox = [left, top, right, bottom];
    const members = new Set([...group, ...posts].map(rule => rule.box));
    const interior: PdfiumBox = [left + 1, top + 1, right - 1, bottom - 1];
    if (boxes.some(box => !members.has(box) && overlaps(box, interior))) continue;
    if (grid) return;
    grid = { x, y, bbox };
  }
  return grid;
}

function cellIndex(start: number, end: number, edges: readonly number[]): number | undefined {
  const center = (start + end) / 2;
  let low = 0, high = edges.length - 1;
  while (low + 1 < high) {
    const middle = (low + high) >>> 1;
    if (center < edges[middle]!) high = middle;
    else low = middle;
  }
  if (start >= edges[low]! - tolerance && end <= edges[high]! + tolerance) return low;
}

interface CellPart { span: Segment; baseline: number; left: number; em: number }
interface Row { cells: CellPart[][]; sourceStart: number; sourceEnd: number }

function addGlyph(part: CellPart[], line: number, start: number, end: number, glyph: PdfiumCharacter): boolean {
  const { horizontalBaseline: baseline, fontSize: em } = glyph;
  if (baseline === undefined || !Number.isFinite(baseline) || !Number.isFinite(em) || em <= 0 || glyph.generated || glyph.unicodeMapError) return false;
  const left = glyph.bbox![0], previous = part.at(-1);
  if (previous && Math.abs(previous.baseline - baseline) <= Math.min(previous.em, em) * 0.15) {
    if (left < previous.left - tolerance || previous.span[0] !== line) return false;
    previous.span[2] = end;
    previous.left = left;
  } else {
    if (previous && previous.baseline - baseline < Math.min(previous.em, em) * 0.5) return false;
    part.push({ span: [line, start, end], baseline, left, em });
  }
  return true;
}

export function pdfRuledTable(rules: readonly PdfiumBox[], characters: readonly PdfiumCharacter[], sourceLines: readonly string[],
  width: number): PdfTableRow[] | undefined {
  const grid = findGrid(rules);
  if (!grid) return;
  const { x, y, bbox } = grid;
  const rows: Row[] = Array.from({ length: y.length - 1 }, () => ({
    cells: Array.from({ length: x.length - 1 }, () => []), sourceStart: 0, sourceEnd: 0,
  }));
  let line = 1, offset = 0, previousCr = false, previousRow = -1;
  let containsCellText = false, external = false, tableEnded = false;
  for (const glyph of characters) for (const scalar of glyph.text) {
    if (scalar === '\r' || scalar === '\n') {
      if (scalar === '\r' || !previousCr) {
        line++;
        offset = 0;
        containsCellText = false;
        external = false;
      }
      previousCr = scalar === '\r';
      continue;
    }
    previousCr = false;
    const start = offset;
    offset += scalar.length;
    if (pdfWhitespaceOnly(scalar)) continue;
    const position = glyph.bbox;
    if (!position?.every(Number.isFinite)) return;
    const clip = glyph.rectangularClip;
    const visible: PdfiumBox = clip
      ? [Math.max(position[0], clip[0]), Math.max(position[1], clip[1]), Math.min(position[2], clip[2]), Math.min(position[3], clip[3])]
      : position;
    if (!overlaps(visible, bbox)) {
      if (containsCellText) return;
      external = true;
      if (previousRow >= 0) tableEnded = true;
      continue;
    }
    if (tableEnded || external || isPua(scalar)) return;
    const rowIndex = cellIndex(visible[1], visible[3], y), column = cellIndex(visible[0], visible[2], x);
    if (rowIndex === undefined || column === undefined || rowIndex < previousRow) return;
    const row = rows[rowIndex]!;
    row.sourceStart ||= line;
    if (row.sourceEnd && line > row.sourceEnd + 1) return;
    row.sourceEnd = line;
    if (!addGlyph(row.cells[column]!, line, start, offset, glyph)) return;
    previousRow = rowIndex;
    containsCellText = true;
  }
  if (rows.some(row => !row.sourceStart) || rows.filter(row => row.cells.filter(parts => parts.length).length >= 2).length < 3) return;
  const result: PdfTableRow[] = [];
  for (const [index, row] of rows.entries()) {
    const cells = row.cells.map(parts => parts.map(({ span }) => span));
    const sourceLineRange: [number, number] = [row.sourceStart, row.sourceEnd + 1];
    const previous = result.at(-1);
    if (previous && previous.sourceLineRange[1] < sourceLineRange[0]
      || renderPdfTableRow(cells, sourceLines).length > width) return;
    result.push({ bbox: [x[0]!, y[index]!, x.at(-1)!, y[index + 1]!], sourceLineRange, cells });
  }
  const sourceRange: [number, number] = [result[0]!.sourceLineRange[0], result.at(-1)!.sourceLineRange[1]];
  if (tableCoversSource(result.flatMap(row => row.cells), sourceRange, sourceLines)) return result;
}

export function tableCoversSource(cells: PdfTableCells, [first, end]: [number, number], lines: readonly string[]): boolean {
  const spans = cells.flat().sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  let range = 0;
  for (let line = first; line < end; line++) {
    const text = lines[line - 1];
    if (text === undefined) return false;
    let offset = 0;
    while (spans[range]?.[0] === line) {
      const [, start, end] = spans[range++]!;
      if (start < offset || end <= start || end > text.length
        || /[\udc00-\udfff]/u.test(text[start]!) || /[\ud800-\udbff]/u.test(text[end - 1]!)
        || !pdfWhitespaceOnly(text.slice(offset, start)) || pdfWhitespaceOnly(text.slice(start, end))) return false;
      offset = end;
    }
    if (!pdfWhitespaceOnly(text.slice(offset))) return false;
  }
  return range === spans.length;
}

export function renderPdfTableRow(cells: PdfTableCells, lines: readonly string[]): string {
  const values = cells.map(parts => parts.map(([line, start, end]) => escapePdfControls(expandPdfTabs(lines[line - 1]!.slice(start, end))
    .replaceAll('\\', '\\\\').replaceAll('|', '\\|').replaceAll('<br>', '&lt;br&gt;'))).join('<br>'));
  return `| ${values.join(' | ')} |`;
}
