import { union } from './pptx-geometry.js';
import { isObjectMarker } from './pptx-compat-objects.js';
import { joinedParagraphs } from './pptx-text.js';
import { P, child, isNamespace } from './pptx-xml.js';
import type { PptxBox, PptxShapeNode } from './pptx-types.js';

const GRID_LINE_TOLERANCE = 25_400;
const MAX_GRID_CELLS = 10_000;
const BLOCKING_TAGS = new Set(['pic', 'graphicFrame', 'contentPart', 'cxnSp']);

interface GridCell { row: number; column: number; rowSpan: number; colSpan: number; text: string; shapeId: number }
interface ShapeGrid { rows: number; columns: number; cells: GridCell[]; box: PptxBox; columnEdges: number[]; rowEdges: number[] }
interface Candidate { outer: PptxBox | null; inner: PptxBox; text: string; shapeId: number }

function* leaves(node: PptxShapeNode): IterableIterator<PptxShapeNode> {
  if (!node.isGroup) yield node;
  for (const child of node.children) yield* leaves(child);
}

function gridCandidates(group: PptxShapeNode, slideNumber?: number): Candidate[] | null {
  const found: Candidate[] = [];
  for (const childNode of group.children) {
    const shapes = [...leaves(childNode)];
    if (shapes.some(({ element }) => isNamespace(element.ns, P) && BLOCKING_TAGS.has(element.local) || isObjectMarker(element))) return null;
    const texts = shapes.map(node => ({ node, text: joinedParagraphs(child(node.element, P, 'txBody'), slideNumber) })).filter(({ text }) => text);
    if (!texts.length) continue;
    if (texts.some(({ node }) => !node.gridTrusted || !node.box)) return null;
    if (childNode.isGroup && texts.length > 1) {
      const nested = gridCandidates(childNode, slideNumber);
      if (!nested) return null;
      for (const candidate of nested) found.push(candidate);
    } else {
      const { node, text } = texts[0]!;
      const outer = shapes.every(shape => shape.box) ? union(shapes.map(shape => shape.box)) : null;
      found.push({ outer, inner: node.box!, text, shapeId: node.shapeId });
    }
    if (found.length > MAX_GRID_CELLS) return null;
  }
  return found;
}

function gridLines(values: number[]): number[] {
  const lines = [];
  values.sort((left, right) => left - right);
  let first = values[0]!, sum = 0, amount = 0;
  for (const value of values) {
    if (value - first > GRID_LINE_TOLERANCE) {
      lines.push(first + sum / amount);
      first = value;
      sum = 0;
      amount = 0;
    }
    sum += value - first;
    amount++;
  }
  if (amount) lines.push(first + sum / amount);
  return lines;
}

function lineIndex(lines: number[], value: number): number | undefined {
  let low = 0, high = lines.length;
  while (low < high) {
    const middle = (low + high) >>> 1;
    if (lines[middle]! < value) low = middle + 1;
    else high = middle;
  }
  const before = low > 0 ? Math.abs(lines[low - 1]! - value) : Infinity;
  const after = low < lines.length ? Math.abs(lines[low]! - value) : Infinity;
  if (Math.min(before, after) > GRID_LINE_TOLERANCE) return undefined;
  return before <= after ? low - 1 : low;
}

export function tiled(candidates: Pick<Candidate, 'text' | 'shapeId'>[], boxes: PptxBox[]): ShapeGrid | null {
  const columnEdges = gridLines(boxes.flatMap(box => [box[0], box[2]]));
  const rowEdges = gridLines(boxes.flatMap(box => [box[1], box[3]]));
  const rows = rowEdges.length - 1, columns = columnEdges.length - 1;
  if (rows < 2 || columns < 2 || rows * columns > MAX_GRID_CELLS) return null;
  const cells: GridCell[] = [], occupied = new Set<number>(), coveredRows = new Set<number>(), coveredColumns = new Set<number>();
  for (const [index, [l, t, r, b]] of boxes.entries()) {
    const left = lineIndex(columnEdges, l), right = lineIndex(columnEdges, r);
    const top = lineIndex(rowEdges, t), bottom = lineIndex(rowEdges, b);
    if (left === undefined || right === undefined || top === undefined || bottom === undefined || left >= right || top >= bottom) return null;
    for (let row = top; row < bottom; row++) for (let column = left; column < right; column++) {
      const position = row * columns + column;
      if (occupied.has(position)) return null;
      occupied.add(position);
      coveredRows.add(row);
      coveredColumns.add(column);
    }
    const { text, shapeId } = candidates[index]!;
    cells.push({ row: top, column: left, rowSpan: bottom - top, colSpan: right - left, text, shapeId });
  }
  return occupied.size >= 0.75 * rows * columns && coveredRows.size === rows && coveredColumns.size === columns
    ? { rows, columns, cells, box: union(boxes)!, columnEdges, rowEdges } : null;
}

function aligned(candidates: Candidate[], boxes: PptxBox[]): ShapeGrid | null {
  const columnEdges = gridLines(boxes.map(box => box[0])), rowEdges = gridLines(boxes.map(box => box[1]));
  const rows = rowEdges.length, columns = columnEdges.length;
  if (rows < 2 || columns < 2 || rows * columns !== candidates.length) return null;
  const cells: GridCell[] = [], occupied = new Set<number>();
  for (const [index, [l, t]] of boxes.entries()) {
    const row = lineIndex(rowEdges, t), column = lineIndex(columnEdges, l);
    if (row === undefined || column === undefined) return null;
    const position = row * columns + column;
    if (occupied.has(position)) return null;
    occupied.add(position);
    const { text, shapeId } = candidates[index]!;
    cells.push({ row, column, rowSpan: 1, colSpan: 1, text, shapeId });
  }
  const box = union(boxes)!;
  return { rows, columns, cells, box, columnEdges: [...columnEdges, box[2]], rowEdges: [...rowEdges, box[3]] };
}

export function detectShapeGrid(group: PptxShapeNode, slideNumber?: number): ShapeGrid | null {
  if (!group.gridTrusted) return null;
  const candidates = gridCandidates(group, slideNumber);
  if (!candidates || candidates.length < 4) return null;
  const inner = candidates.map(candidate => candidate.inner);
  if (candidates.every(candidate => candidate.outer)) {
    const outer = candidates.map(candidate => candidate.outer!);
    const grid = tiled(candidates, outer);
    if (grid) return grid;
    if (outer.every((box, index) => box.every((edge, axis) => edge === inner[index]![axis]))) return aligned(candidates, inner);
  }
  return tiled(candidates, inner) ?? aligned(candidates, inner);
}
