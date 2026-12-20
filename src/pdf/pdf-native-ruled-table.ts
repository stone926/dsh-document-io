import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { escapePdfControls } from './pdf-native-diagnostics.js';
import { escapePdfInlineSource } from './pdf-native-inline-styles.js';
import { findRuledGrid, strokedGrid, overlaps, ruleTolerance as tolerance, type GridCell, type RuledGrid } from './pdf-native-ruled-geometry.js';
import { expandPdfTabs, pdfWhitespaceOnly } from './pdf-native-source.js';
import { decodePdfPuaFragment } from './pdf-native-pua.js';

type Segment = [sourceLine: number, start: number, end: number];
type ProjectCellText = (source: string, span: Segment) => string;
export type PdfTableCells = Segment[][];
export type PdfTableCellSpans = ([rows: number, columns: number] | null)[];
export interface PdfTableRow {
  bbox: PdfiumBox;
  sourceLineRange: [number, number];
  cells: PdfTableCells;
  cellSpans?: PdfTableCellSpans;
  cellLineContinuations?: number[][];
  emptyRowsBefore?: number;
  openTop?: true;
  borders?: 'stroked';
  aside?: { span: Segment; box: PdfiumBox };
}

function bandIndex(start: number, end: number, edges: readonly number[]): number {
  const center = (start + end) / 2;
  let low = 0, high = edges.length - 1;
  while (low + 1 < high) {
    const middle = (low + high) >>> 1;
    if (center < edges[middle]!) high = middle;
    else low = middle;
  }
  return low;
}

function covers(box: PdfiumBox, left: number, top: number, right: number, bottom: number): boolean {
  return box[0] >= left - tolerance && box[1] >= top - tolerance && box[2] <= right + tolerance && box[3] <= bottom + tolerance;
}

function gridCell(grid: RuledGrid, visible: PdfiumBox, position: PdfiumBox, clip?: PdfiumBox): { cell: GridCell; clipped: boolean } | undefined {
  const { x, y, xPaint, yPaint, cells } = grid;
  if (clip && visible.some((coordinate, index) => coordinate !== position[index])) {
    const clipped = cells[bandIndex(clip[1], clip[3], y)]![bandIndex(clip[0], clip[2], x)]!;
    const { row, column, bottom, right } = clipped;
    if (covers(clip, xPaint[column]![0], yPaint[row]![0], xPaint[right]![1], yPaint[bottom]![1])) return { cell: clipped, clipped: true };
  }
  const nominal = cells[bandIndex(visible[1], visible[3], y)]![bandIndex(visible[0], visible[2], x)]!;
  const { row, column, bottom, right } = nominal;
  if (covers(visible, x[column]!, y[row]!, x[right]!, y[bottom]!)) return { cell: nominal, clipped: false };
}

interface CellPart { spans: Segment[]; baseline: number; left: number; em: number }
interface Row { cells: CellPart[][]; sourceStart: number; sourceEnd: number; aside?: PdfTableRow['aside'] }

function rightAside(row: Row, previous: PdfiumCharacter, glyph: PdfiumCharacter, edge: number, top: number, bottom: number,
  [line, start, end]: Segment, text: string) {
  const b = glyph.bbox!, a = previous.bbox!, em = glyph.fontSize;
  if (!a || !glyph.textObjectIndex || !previous.textObjectIndex || !em || !previous.fontSize
    || glyph.generated || glyph.unicodeMapError || glyph.textRenderMode === 3 || glyph.textRenderMode === 7
    || glyph.horizontalBaseline === undefined || previous.horizontalBaseline === undefined
    || Math.abs(glyph.horizontalBaseline - previous.horizontalBaseline) > Math.min(em, previous.fontSize) * .15
    || b[1] < top || b[3] > bottom || b[0] + b[2] < 2 * edge || b[0] > edge + 12 * em) return false;
  const note = row.aside;
  if (note) {
    if (line !== note.span[0] || start < note.span[2] || end - note.span[1] > 64
      || previous.textObjectIndex !== glyph.textObjectIndex || b[0] < a[0] || b[0] - a[2] > em) return false;
    note.span[2] = end;
    note.box[1] = Math.min(note.box[1], b[1]);
    note.box[2] = Math.max(note.box[2], b[2]);
    note.box[3] = Math.max(note.box[3], b[3]);
    return true;
  }
  // Some producers put a margin note and the last cell in one text
  // line. Keep it outside the grid only across a clear physical gap.
  const last = row.cells.at(-1)?.at(-1)?.spans.at(-1);
  if (!last || last[0] !== line || start <= last[2] || !pdfWhitespaceOnly(text.slice(last[2], start))
    || previous.textObjectIndex === glyph.textObjectIndex || b[0] - a[2] < 2 * Math.max(em, previous.fontSize)
    || b[0] > edge + 1.5 * em) return false;
  row.aside = { span: [line, start, end], box: [...b] };
  return true;
}

function addGlyph(part: CellPart[], span: Segment, glyph: PdfiumCharacter, sourceLine: string): boolean {
  const { horizontalBaseline: baseline, fontSize: em } = glyph;
  if (baseline === undefined || !Number.isFinite(baseline) || !Number.isFinite(em) || em <= 0 || glyph.generated
    || glyph.unicodeMapError && glyph.glyphFinding?.reason !== 'unresolved-font-code') return false;
  const left = glyph.bbox![0], previous = part.at(-1);
  if (previous && Math.abs(previous.baseline - baseline) <= Math.min(previous.em, em) * 0.15) {
    if (left < previous.left - tolerance) return false;
    const priorSpan = previous.spans.at(-1)!;
    if (priorSpan[0] === span[0] && pdfWhitespaceOnly(sourceLine.slice(priorSpan[2], span[1]))) priorSpan[2] = span[2];
    else previous.spans.push(span);
    previous.left = left;
  } else {
    if (previous && previous.baseline - baseline < Math.min(previous.em, em) * 0.5) return false;
    part.push({ spans: [span], baseline, left, em });
  }
  return true;
}

export function pdfRuledTable(rules: readonly PdfiumBox[], characters: readonly PdfiumCharacter[], sourceLines: readonly string[],
  width: number, project?: ProjectCellText, shapes?: import('./pdfium-engine-shapes.js').PdfPageShapes): PdfTableRow[] | undefined {
  const ruled = findRuledGrid(rules);
  const rows = ruled && readGrid(ruled, characters, sourceLines, width, project);
  if (rows) return rows;
  const stroked = strokedGrid(shapes);
  return stroked && readGrid(stroked, characters, sourceLines, width, project)?.map(row => ({ ...row, borders: 'stroked' }));
}

function readGrid(grid: RuledGrid, characters: readonly PdfiumCharacter[], sourceLines: readonly string[],
  width: number, project?: ProjectCellText): PdfTableRow[] | undefined {
  const { x, y, bbox } = grid;
  const rows: Row[] = Array.from({ length: y.length - 1 }, () => ({
    cells: Array.from({ length: x.length - 1 }, () => []), sourceStart: 0, sourceEnd: 0,
  }));
  let line = 1, offset = 0, previousCr = false, previousRow = -1;
  let prior: PdfiumCharacter | undefined;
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
    const placement = gridCell(grid, visible, position, clip);
    if (placement && glyph.blankPaint) return;
    if (!placement && containsCellText && prior && rightAside(rows[previousRow]!, prior, glyph,
      bbox[2], y[previousRow]!, y[previousRow + 1]!, [line, start, offset], sourceLines[line - 1]!)) {
      prior = glyph;
      continue;
    }
    if (!placement && !overlaps(visible, bbox)) {
      if (containsCellText) return;
      external = true;
      if (previousRow >= 0) tableEnded = true;
      continue;
    }
    if (tableEnded || external) return;
    if (!placement || placement.cell.row < previousRow && !placement.clipped) return;
    const { row: rowIndex, column } = placement.cell;
    const row = rows[rowIndex]!;
    row.sourceStart ||= line;
    row.sourceEnd = line;
    if (row.aside || !addGlyph(row.cells[column]!, [line, start, offset], glyph, sourceLines[line - 1]!)) return;
    prior = glyph;
    previousRow = Math.max(previousRow, rowIndex);
    containsCellText = true;
  }
  if (!rows[0]!.sourceStart || !rows.at(-1)!.sourceStart
    || rows.filter(row => row.cells.filter(parts => parts.length).length >= 2).length < 3) return;
  const result: PdfTableRow[] = [];
  let emptyRowsBefore = 0;
  for (const [index, row] of rows.entries()) {
    const topology = grid.cells[index]!;
    if (!row.sourceStart) {
      if (topology.some(cell => cell.row !== index || cell.bottom !== index + 1)) return;
      emptyRowsBefore++;
      continue;
    }
    const cells = row.cells.map(parts => parts.flatMap(({ spans }) => spans));
    const continuations = row.cells.map(parts => {
      const joined: number[] = [];
      let offset = 0;
      for (const { spans } of parts) {
        for (let i = 1; i < spans.length; i++) joined.push(offset + i);
        offset += spans.length;
      }
      return joined;
    });
    const cellLineContinuations = continuations.some(indices => indices.length) ? continuations : undefined;
    const cellSpans = topology.map(({ row, column, bottom, right }, indexInRow): PdfTableCellSpans[number] =>
      row === index && column === indexInRow ? [bottom - row, right - column] : null);
    const merged = cellSpans.some(span => !span || span[0] !== 1 || span[1] !== 1) ? cellSpans : undefined;
    const sourceLineRange: [number, number] = [row.sourceStart, row.sourceEnd + 1];
    const projected: PdfTableRow = { bbox: [x[0]!, y[index]!, x.at(-1)!, y[index + 1]!], sourceLineRange, cells,
      ...(merged && { cellSpans: merged }), ...(cellLineContinuations && { cellLineContinuations }),
      ...(emptyRowsBefore && { emptyRowsBefore }), ...(index === 0 && grid.openTop && { openTop: true }) };
    if (row.aside) {
      if (row.aside.box[2] <= bbox[2] || row.aside.box[2] - bbox[2] < row.aside.box[3] - row.aside.box[1]) return;
      projected.aside = row.aside;
    }
    // The line budget controls presentation. Keep even very wide rows
    // available as one set of cells and bound the expansion per row.
    if (renderPdfTableRow(projected, sourceLines, project).length > width * 256) return;
    result.push(projected);
    emptyRowsBefore = 0;
  }
  if (tableCoversSource(result.flatMap(row => row.aside ? [...row.cells, [row.aside.span]] : row.cells), pdfTableSourceRange(result), sourceLines)) return result;
}

export function pdfTableSourceRange(rows: readonly PdfTableRow[]): [number, number] {
  return [Math.min(...rows.map(row => row.sourceLineRange[0])), Math.max(...rows.map(row => row.sourceLineRange[1]))];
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

type TableRowText = Pick<PdfTableRow, 'cells' | 'cellSpans' | 'cellLineContinuations' | 'aside'>;

export function pdfTableCellProjector(lineOffsets: readonly number[], decoded: ReadonlyMap<number, string>): ProjectCellText {
  return (text, [line, start]) => decodePdfPuaFragment(text, lineOffsets[line - 1]! + start, decoded);
}

export function pdfTableCellCovers(cells: PdfTableCells, line: number, start: number, length: number): boolean {
  return cells.some(cell => cell.some(([sourceLine, from, to]) => sourceLine === line && from <= start && start + length <= to));
}

export function pdfTableValues({ cells, cellSpans, cellLineContinuations }: TableRowText, lines: readonly string[], project?: ProjectCellText) {
  const values = [];
  for (const [index, parts] of cells.entries()) {
    const span = cellSpans?.[index];
    if (span === null) continue;
    const [rows, columns] = span ?? [1, 1];
    const joined = cellLineContinuations?.[index];
    let continuation = 0;
    const segments = parts.map((span, part) => {
      const [line, start, end] = span;
      const continues = joined?.[continuation] === part;
      if (continues) continuation++;
      const raw = lines[line - 1]!.slice(start, end);
      return { newLine: part > 0 && !continues, text: expandPdfTabs(project ? project(raw, span) : raw) };
    });
    values.push({ index, rows, columns, segments });
  }
  return values;
}

export function renderPdfTableRow(source: TableRowText, lines: readonly string[], project?: ProjectCellText): string {
  const { aside } = source;
  const values = pdfTableValues(source, lines, project).map(({ rows, columns, segments }) => {
    const marks = [...(rows > 1 ? [`rowspan=${rows}`] : []), ...(columns > 1 ? [`colspan=${columns}`] : [])];
    const value = segments.map(({ newLine, text }) => (newLine ? '<br>' : '') + escapePdfControls(escapePdfInlineSource(
      text.replaceAll('\\', '\\\\').replaceAll('|', '\\|').replaceAll('<br>', '&lt;br&gt;'))))
      .join('').replace(/^\[(?:rowspan=[1-9]\d*(?: colspan=[1-9]\d*)?|colspan=[1-9]\d*)\]/u, '\\$&');
    return marks.length ? `[${marks.join(' ')}]${value ? ` ${value}` : ''}` : value;
  });
  const row = `| ${values.join(' | ')} |`;
  if (!aside) return row;
  const [line, start, end] = aside.span;
  const note = lines[line - 1]!.slice(start, end);
  return row + '  [right] ' + escapePdfControls(escapePdfInlineSource(project ? project(note, aside.span) : note));
}
