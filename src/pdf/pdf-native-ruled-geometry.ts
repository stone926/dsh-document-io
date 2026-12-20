import type { PdfPageShapes } from './pdfium-engine-shapes.js';
import type { PdfiumBox } from './pdfium-engine.js';

export const ruleTolerance = 0.25;
const maxRuleThickness = 2;
const maxGridCells = 4096;

interface Rule { coordinate: number; low: number; high: number; start: number; end: number; box: PdfiumBox }
interface Axis { coordinate: number; pieces: Rule[] }
export interface GridCell { row: number; column: number; bottom: number; right: number }
export interface RuledGrid {
  x: number[];
  y: number[];
  xPaint: [number, number][];
  yPaint: [number, number][];
  bbox: PdfiumBox;
  cells: GridCell[][];
  openTop: boolean;
}

function near(a: number, b: number): boolean {
  return Math.abs(a - b) <= ruleTolerance;
}

export function overlaps(a: PdfiumBox, b: PdfiumBox): boolean {
  return a[0] < b[2] && a[2] > b[0] && a[1] < b[3] && a[3] > b[1];
}

function axesOf(rules: Rule[]): Axis[] {
  const axes: Axis[] = [];
  for (const rule of rules.sort((a, b) => a.coordinate - b.coordinate)) {
    const axis = axes.at(-1);
    if (axis && near(axis.coordinate, rule.coordinate)) axis.pieces.push(rule);
    else axes.push({ coordinate: rule.coordinate, pieces: [rule] });
  }
  return axes;
}

function spanGroups(rules: Rule[]): Rule[][] {
  const groups: Rule[][] = [];
  for (const rule of rules) {
    const group = groups.find(([first]) => near(first!.start, rule.start) && near(first!.end, rule.end));
    if (group) group.push(rule);
    else groups.push([rule]);
  }
  return groups;
}

function paintBounds(axes: Axis[]): [number, number][] {
  return axes.map(({ coordinate, pieces }) => [
    Math.min(coordinate, ...pieces.map(piece => piece.low)), Math.max(coordinate, ...pieces.map(piece => piece.high)),
  ]);
}

function nearStrip(value: number, low: number, high: number): boolean {
  return value >= low - ruleTolerance && value <= high + ruleTolerance;
}

function endPost(axes: Axis[], endpoint: number, top: number, bottom: number): Axis | undefined {
  const candidates = axes.filter(axis => axis.pieces.some(piece => nearStrip(endpoint, piece.low, piece.high)
    && piece.end >= top - ruleTolerance && piece.start <= bottom + ruleTolerance));
  if (candidates.length === 1) return candidates[0];
}

type Edge = 'present' | 'absent' | 'partial';

function edge(axis: Axis, from: Axis, to: Axis): Edge {
  const start = from.coordinate, end = to.coordinate;
  const own = axis.pieces.filter(piece => piece.end > start + ruleTolerance && piece.start < end - ruleTolerance);
  // A post ending at the far edge of a thick horizontal stroke still
  // finishes on that row. Its cap does not divide the merged cell below.
  const pad = maxRuleThickness / 2;
  const insideStart = Math.max(start + pad, ...from.pieces.map(piece => piece.high)) + ruleTolerance;
  const insideEnd = Math.min(end - pad, ...to.pieces.map(piece => piece.low)) - ruleTolerance;
  if (!own.some(piece => piece.end > insideStart && piece.start < insideEnd)) return 'absent';

  const axisLow = axis.pieces.length ? Math.min(axis.coordinate, ...axis.pieces.map(piece => piece.low)) : axis.coordinate;
  const axisHigh = axis.pieces.length ? Math.max(axis.coordinate, ...axis.pieces.map(piece => piece.high)) : axis.coordinate;
  const coverage: [number, number][] = own.map(({ start, end }) => [start, end]);
  for (const crossing of [from, to]) for (const piece of crossing.pieces) {
    if (piece.start <= axisHigh + ruleTolerance && piece.end >= axisLow - ruleTolerance) coverage.push([piece.low, piece.high]);
  }
  coverage.sort((a, b) => a[0] - b[0]);
  let covered = start;
  for (const [low, high] of coverage) {
    if (high < covered) continue;
    if (low > covered + ruleTolerance) break;
    covered = high;
    if (covered >= end - ruleTolerance) return 'present';
  }
  return 'partial';
}

function gridCells(horizontal: boolean[][], vertical: boolean[][]): GridCell[][] | undefined {
  const rows = vertical.length, columns = horizontal[0]!.length;
  const cells = Array.from({ length: rows }, () => Array<GridCell>(columns));
  for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) {
    if (cells[row]![column]) continue;
    let right = column + 1, bottom = row + 1;
    while (!vertical[row]![right]) right++;
    while (!horizontal[bottom]![column]) bottom++;
    const cell = { row, column, bottom, right };
    for (let r = row; r < bottom; r++) for (let c = column; c < right; c++) {
      if (cells[r]![c] || vertical[r]![c] !== (c === column) || horizontal[r]![c] !== (r === row)
        || c === right - 1 && !vertical[r]![right] || r === bottom - 1 && !horizontal[bottom]![c]) return;
      cells[r]![c] = cell;
    }
  }
  return cells;
}

function candidate(group: Rule[], horizontal: Axis[], vertical: Axis[], boxes: readonly PdfiumBox[]): RuledGrid | undefined {
  const top = Math.min(...group.map(rule => rule.coordinate)), bottom = Math.max(...group.map(rule => rule.coordinate));
  const { start, end } = group[0]!;
  const leftPost = endPost(vertical, start, top, bottom), rightPost = endPost(vertical, end, top, bottom);
  if (!leftPost || !rightPost) return;
  const left = leftPost.coordinate, right = rightPost.coordinate;
  const outer = [leftPost, rightPost].map(axis => axis.pieces.filter(piece => piece.end >= top - maxRuleThickness
    && piece.start <= bottom + maxRuleThickness));
  const extentTop = Math.min(...outer.flat().map(piece => piece.start));
  const endings = outer.map(pieces => Math.max(...pieces.map(piece => piece.end)));
  const shorter = Math.min(...endings), longer = Math.max(...endings);
  const terminal = longer - shorter >= 4 && group.find(rule => nearStrip(shorter, rule.low, rule.high));
  const extentBottom = terminal ? terminal.high : longer;
  const columns = vertical.filter(axis => axis.coordinate >= left && axis.coordinate <= right
    && axis.pieces.some(piece => piece.start < extentBottom && piece.end > extentTop));
  const rows = horizontal.filter(axis => {
    const low = Math.min(axis.coordinate, ...axis.pieces.map(piece => piece.low));
    const high = Math.max(axis.coordinate, ...axis.pieces.map(piece => piece.high));
    return high >= extentTop - ruleTolerance && low <= extentBottom + ruleTolerance
      && axis.pieces.some(piece => piece.start < right && piece.end > left);
  });
  if (columns.length < 3 || columns.length > 49 || rows.length < 4 || rows.length > 257) return;

  const first = rows[0]!.coordinate;
  const openTop = first - extentTop >= 4 && columns.every(axis => axis.pieces.some(piece => near(piece.start, extentTop)
    && piece.end >= first - maxRuleThickness / 2 - ruleTolerance));
  if (openTop) rows.unshift({ coordinate: extentTop, pieces: [] });
  const x = columns.map(axis => axis.coordinate), y = rows.map(axis => axis.coordinate);
  if ((x.length - 1) * (y.length - 1) > maxGridCells || y.length > 257
    || [x, y].some(points => points.some((point, index) => index > 0 && point - points[index - 1]! < 4))
    || y[0]! - extentTop > maxRuleThickness || extentBottom - y.at(-1)! > maxRuleThickness) return;
  const bbox: PdfiumBox = [left, y[0]!, right, y.at(-1)!];
  const members = new Set([...rows, ...columns].flatMap(axis => axis.pieces.map(piece => piece.box)));
  const interior: PdfiumBox = [left + 1, bbox[1] + 1, right - 1, bbox[3] - 1];
  if (boxes.some(box => !members.has(box) && overlaps(box, interior))) return;

  const horizontalEdges = rows.map(row => columns.slice(1).map((to, i) => edge(row, columns[i]!, to)));
  const verticalEdges = rows.slice(1).map((to, i) => columns.map(column => edge(column, rows[i]!, to)));
  if (horizontalEdges.some(edges => edges.includes('partial')) || verticalEdges.some(edges => edges.includes('partial'))
    || !openTop && horizontalEdges[0]!.some(edge => edge !== 'present')
    || horizontalEdges.at(-1)!.some(edge => edge !== 'present')
    || verticalEdges.some(edges => edges[0] !== 'present' || edges.at(-1) !== 'present')) return;
  const cells = gridCells(horizontalEdges.map((edges, i) => edges.map(edge => i === 0 && openTop || edge === 'present')),
    verticalEdges.map(edges => edges.map(edge => edge === 'present')));
  if (cells) return { x, y, xPaint: paintBounds(columns), yPaint: paintBounds(rows), bbox, cells, openTop };
}

function coalesceHorizontalAxes(rows: readonly Axis[], columns: readonly Axis[]): Rule[] {
  const coalesced: Rule[] = [];
  const gapLimit = maxRuleThickness + ruleTolerance;
  for (const row of rows) {
    const ordered = [...row.pieces].sort((a, b) => a.start - b.start || a.end - b.end);
    let current: Rule | undefined;
    for (const piece of ordered) {
      if (!current) {
        current = { ...piece };
        continue;
      }
      const gap = piece.start - current.end;
      const touches = gap <= ruleTolerance || (gap <= gapLimit && columns.some(col =>
        col.coordinate >= current!.end - ruleTolerance && col.coordinate <= piece.start + ruleTolerance
        && col.pieces.some(vert => vert.start <= row.coordinate + gapLimit && vert.end >= row.coordinate - gapLimit)));
      if (touches) {
        current.end = Math.max(current.end, piece.end);
        current.low = Math.min(current.low, piece.low);
        current.high = Math.max(current.high, piece.high);
      } else {
        coalesced.push(current);
        current = { ...piece };
      }
    }
    if (current) coalesced.push(current);
  }
  return coalesced;
}

export function findRuledGrid(boxes: readonly PdfiumBox[]): RuledGrid | undefined {
  if (boxes.length < 7 || boxes.length > maxGridCells) return;
  const horizontal: Rule[] = [], vertical: Rule[] = [];
  for (const box of boxes) {
    const [left, top, right, bottom] = box;
    if (right - left > bottom - top) horizontal.push({ coordinate: (top + bottom) / 2, low: top, high: bottom, start: left, end: right, box });
    else vertical.push({ coordinate: (left + right) / 2, low: left, high: right, start: top, end: bottom, box });
  }
  if (horizontal.length < 4 || vertical.length < 3) return;
  const rows = axesOf(horizontal), columns = axesOf(vertical);
  let grid: RuledGrid | undefined;
  for (const group of spanGroups(coalesceHorizontalAxes(rows, columns))) {
    if (group.length < 4) continue;
    const next = candidate(group, rows, columns, boxes);
    if (!next) continue;
    if (grid && grid.bbox.some((coordinate, i) => !near(coordinate, next.bbox[i]!))) return;
    grid = next;
  }
  return grid;
}

function matchesCellFills(grid: RuledGrid, shapes: PdfPageShapes) {
  const { x, y } = grid;
  const fills = new Set<string>();
  for (const { kind, fill, box } of shapes.frames) {
    if (!fill || kind !== 'rectangle') continue;
    const key = box.map((value, i) => (i % 2 ? y : x).findIndex(edge => near(edge, value)));
    if (!key.includes(-1)) fills.add(key.join());
  }
  return grid.cells.every(row => row.every(cell => fills.has([cell.column, cell.row, cell.right, cell.bottom].join())));
}

export function strokedGrid(shapes: PdfPageShapes | undefined): RuledGrid | undefined {
  if (!shapes || shapes.overflow || shapes.lines.length < 7) return;
  const borders: PdfiumBox[] = [], light: PdfiumBox[] = [];
  for (const { from: [x, y], to: [u, v], dashed, width, white, blockArrow } of shapes.lines) {
    if (blockArrow || dashed || !width || width <= 0 || width > 4 || Math.hypot(x - u, y - v) < 4) continue;
    const half = width / 2, candidates = white ? light : borders;
    if (Math.abs(x - u) < .02) candidates.push([x - half, Math.min(y, v), u + half, Math.max(y, v)]);
    else if (Math.abs(y - v) < .02) candidates.push([Math.min(x, u), y - half, Math.max(x, u), v + half]);
  }
  const darkGrid = findRuledGrid(borders);
  const lightGrid = findRuledGrid(light);
  // White rules alone can be invisible. Require independent tiled fills
  // that agree with every physical cell, including merged rectangles.
  const confirmed = lightGrid && !lightGrid.openTop && matchesCellFills(lightGrid, shapes) ? lightGrid : undefined;
  if (darkGrid && confirmed) return;
  return confirmed ?? (darkGrid && !darkGrid.openTop ? darkGrid : undefined);
}
