import { unionPdfLineBounds } from './pdf-native-split-script.js';
import type { PdfiumBox } from './pdfium-engine.js';
import type { PdfPageShapes } from './pdfium-engine-shapes.js';
import type { FigureRun } from './pdf-native-figure-labels.js';
import { shapeRow, type PositionedRow, type ShapeRowLayout } from './pdf-native-shape-rows.js';

type Tile = { box: PdfiumBox; labels: FigureRun[] };
type Level = { nodes: Tile[]; note: FigureRun; y: number; height: number };
const cx = ({ box }: Tile) => (box[0] + box[2]) / 2;
const cy = ({ box }: Tile) => (box[1] + box[3]) / 2;
const ellipsis = (r: FigureRun) => /^(?:[…⋯]+|\.{3,})$/u.test(r.text);

function rightNote(nodes: Tile[], shapes: PdfPageShapes, runs: FigureRun[]) {
  const end = nodes.at(-1)!, right = end.box[2];
  const y = cy(end), height = end.box[3] - end.box[1];
  const lines = shapes.lines.filter(edge => edge.dashed && !edge.white && !edge.blockArrow && Math.abs(edge.from[1] - edge.to[1]) <= 1
    && Math.abs(edge.from[1] - y) <= height * .2 && Math.abs(Math.min(edge.from[0], edge.to[0]) - right) <= height
    && Math.abs(edge.from[0] - edge.to[0]) > .6 * height);
  if (lines.length !== 1) return;
  const x = Math.max(lines[0]!.from[0], lines[0]!.to[0]);
  const labels = runs.filter(r => r.bbox[0] >= x - .1 * height && r.bbox[0] <= x + height && r.text.length <= 48
    && Math.abs((r.bbox[1] + r.bbox[3]) / 2 - y) <= height * .4);
  if (labels.length === 1) return { nodes, note: labels[0]!, y, height };
}

function parents(a: Level, b: Level, shapes: PdfPageShapes) {
  const downward = shapes.lines.filter(e => e.blockArrow && !e.white && Math.abs(e.from[1] - a.y - a.height / 2) <= .22 * a.height
    && Math.abs(e.to[1] - b.y + b.height / 2) <= .22 * b.height);
  const owners: (Tile | undefined)[] = [];
  for (const node of b.nodes) {
    const arrows = downward.filter(e => Math.abs(e.to[0] - cx(node)) <= (node.box[2] - node.box[0]) * .25);
    if (!arrows.length && ellipsis(node.labels[0]!)) { owners.push(undefined); continue; }
    if (arrows.length !== 1) return;
    const parent = a.nodes.filter(p => Math.abs(arrows[0]!.from[0] - cx(p)) <= (p.box[2] - p.box[0]) * .25);
    if (parent.length !== 1) return;
    owners.push(parent[0]!);
  }
  const known = owners.filter(p => p !== undefined);
  if (known.length !== downward.length || known.length < 2 || known.some((p, i) => i && cx(p) < cx(known[i - 1]!))) return;
  return owners;
}

// A dashed leader at every level links one separate side column. Group
// siblings by their common arrow tail. A gap remains an explicit ellipsis.
export function levelRows(tiles: Tile[], shapes: PdfPageShapes, runs: FigureRun[]) {
  const first = [...tiles].sort((a, b) => cy(a) - cy(b))[0];
  if (!first || tiles.length < 6 || tiles.length > 64 || tiles.some(n => n.labels.length !== 1)) return;
  const height = first.box[3] - first.box[1];
  const groups: Tile[][] = [];
  for (const tile of [...tiles].sort((a, b) => cy(a) - cy(b))) {
    if (Math.abs(tile.box[3] - tile.box[1] - height) > .2 * height) return;
    const prior = groups.at(-1);
    if (prior && Math.abs(cy(prior[0]!) - cy(tile)) <= .18 * height) prior.push(tile);
    else groups.push([tile]);
  }
  if (groups.length < 3 || groups.length > 12 || groups[0]!.length !== 1 || groups[1]!.length < 2) return;
  const rows: PositionedRow[] = [];
  let previous: Level | undefined;
  let right: number | undefined;
  for (const nodes of groups) {
    nodes.sort((a, b) => cx(a) - cx(b));
    if (nodes.some((n, i) => i && n.box[0] < nodes[i - 1]!.box[2])) return;
    const level = rightNote(nodes, shapes, runs);
    if (!level || right !== undefined && Math.abs(right - level.note.bbox[2]) > height) return;
    right ??= level.note.bbox[2];
    const gaps: ShapeRowLayout['gaps'] = [];
    if (previous) {
      if (level.y - previous.y < height * 1.4) return;
      const parentsAbove = parents(previous, level, shapes);
      if (!parentsAbove) return;
      const omissions = runs.filter(r => r.bbox[1] > previous!.y + height * .5 && r.bbox[3] < level.y - height * .5
        && r.bbox[0] >= nodes[0]!.box[0] && r.bbox[2] <= nodes.at(-1)!.box[2] && ellipsis(r)).sort((a, b) => a.bbox[0] - b.bbox[0]);
      if (omissions.length) rows.push(shapeRow('row', [omissions], 'space'));
      for (let i = 1; i < nodes.length; i++) {
        const parent = parentsAbove[i], prev = parentsAbove[i - 1];
        gaps.push(parent && prev && parent !== prev ? 'column' : 'separate');
      }
    }
    gaps.push('leader');
    rows.push(shapeRow(previous ? 'level' : 'levels', [...nodes.map(n => n.labels), [level.note]], 'space', 'space', { gaps }));
    previous = level;
  }
  return rows;
}

export function leftAnnotation(levels: PositionedRow[], runs: FigureRun[], formula: PositionedRow, lines: number[]) {
  const bounds = levels.map(row => row.bbox).reduce(unionPdfLineBounds);
  const [l, t, r, b] = formula.bbox;
  if (r >= bounds[0] || t < bounds[1] || b > bounds[3] || formula.text.length > 48) return;
  const other = runs.filter(run => !lines.includes(run.span[0]) && run.bbox[2] < bounds[0]
    && run.bbox[1] >= bounds[1] && run.bbox[3] <= bounds[3]);
  const title = other[0];
  if (!title || other.length !== 1 || title.text.length > 32 || !/\p{L}/u.test(title.text)
    || title.bbox[3] >= t || t - title.bbox[3] > title.em || Math.abs(title.bbox[0] + title.bbox[2] - l - r) > title.em) return;
  return title;
}
