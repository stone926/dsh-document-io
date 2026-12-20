import { levelRows } from './pdf-native-levels.js';
import type { PdfPageShapes } from './pdfium-engine-shapes.js';
import type { PdfiumBox } from './pdfium-engine.js';
import type { PdfiumPoint } from './pdfium-engine-vector.js';
import type { FigureRun } from './pdf-native-figure-labels.js';
import { shapeRow, type PositionedRow } from './pdf-native-shape-rows.js';

type Node = { box: PdfiumBox; labels: FigureRun[]; links: Set<Node>; next: Set<Node> };
type Group = { nodes: Node[]; arrow: boolean };
const center = (b: PdfiumBox, axis: 0 | 1) => (b[axis] + b[axis + 2]!) / 2;
const byX = (a: Node, b: Node) => center(a.box, 0) - center(b.box, 0);
const byY = (a: Node, b: Node) => center(a.box, 1) - center(b.box, 1);
const contains = (b: PdfiumBox, a: PdfiumBox, pad = 0) =>
  b[0] <= a[0] + pad && b[1] <= a[1] + pad && b[2] >= a[2] - pad && b[3] >= a[3] - pad;
const runsByPosition = (a: FigureRun, b: FigureRun) =>
  Math.abs(a.baseline - b.baseline) <= Math.min(a.em, b.em) * .25 ? a.bbox[0] - b.bbox[0] : b.baseline - a.baseline;

function incident([x, y]: PdfiumPoint, nodes: Node[]) {
  const hits = nodes.filter(({ box: [l, t, r, b] }) => {
    const pad = Math.min(10, (r - l) * .16, (b - t) * .16);
    return x >= l - pad && x <= r + pad && y >= t - pad && y <= b + pad
      && Math.min(Math.abs(x - l), Math.abs(y - t), Math.abs(x - r), Math.abs(y - b)) <= pad;
  });
  return hits.length === 1 ? hits[0] : undefined;
}

function nodesFor(shapes: PdfPageShapes, runs: FigureRun[], page: { width: number; height: number }) {
  const nodes: Node[] = [];
  for (const { box, fill, kind } of shapes.frames) {
    const w = box[2] - box[0], h = box[3] - box[1];
    if (!fill || w < 16 || h < 12 || w > page.width * .55 || h > page.height * .38) continue;
    if (kind === 'rectangle' && !shapes.frames.some(f => f.stroke && f.kind === kind &&
      f.box.every((n, i) => Math.abs(n - box[i]!) < 1.25))) continue;
    if (nodes.some(n => n.box.every((v, i) => Math.abs(v - box[i]!) < 1))) continue;
    const labels = runs.filter(r => contains(box, r.bbox, 2)).sort(runsByPosition);
    if (!labels.length || labels.length > 5 || labels.some(r => r.text.length > 100)) continue;
    nodes.push({ box, labels, links: new Set(), next: new Set() });
  }
  return nodes.filter(a => !nodes.some(b => a !== b && b.labels.some(r => a.labels.includes(r))));
}

function components(nodes: Node[], shapes: PdfPageShapes) {
  const incomplete = new Set<Node>();
  const undirected = new Set<Node>();
  for (const edge of shapes.lines) {
    if (edge.white || Math.hypot(edge.from[0] - edge.to[0], edge.from[1] - edge.to[1]) < 4) continue;
    const a = incident(edge.from, nodes), b = incident(edge.to, nodes);
    if (!a && !b || a === b) continue;
    if (!a || !b || edge.dashed || a.links.has(b)) {
      if (a) incomplete.add(a);
      if (b) incomplete.add(b);
      continue;
    }
    a.links.add(b);
    b.links.add(a);
    if (edge.blockArrow) a.next.add(b);
    else { undirected.add(a); undirected.add(b); }
  }
  const groups: Group[] = [];
  const seen = new Set<Node>();
  for (const first of nodes) {
    if (seen.has(first) || !first.links.size) continue;
    const related = [first];
    seen.add(first);
    for (const node of related) for (const child of node.links) {
      if (seen.has(child)) continue;
      seen.add(child);
      related.push(child);
    }
    const arrow = related.some(node => node.next.size);
    if (related.length <= 20 && !related.some(node => incomplete.has(node) || arrow && undirected.has(node))) {
      groups.push({ nodes: related, arrow });
    }
  }
  return groups;
}

function columnNotes(nodes: Node[], runs: FigureRun[]) {
  const bottom = Math.max(...nodes.map(n => n.box[3]));
  const rowHeight = Math.min(...nodes.map(n => n.box[3] - n.box[1]));
  const centers = nodes.map(n => center(n.box, 0));
  const spacing = Math.min(...centers.slice(1).map((x, i) => x - centers[i]!));
  const labels = nodes.map((node, i) => runs.filter(run => {
    const [l, t, r, b] = run.bbox;
    return t > bottom && t - bottom < rowHeight * .95 && b < bottom + rowHeight * 1.3
      && Math.abs((l + r) / 2 - centers[i]!) < spacing * .19 && r - l <= spacing * .94;
  }).sort(runsByPosition));
  if (labels.some(items => !items.length || items.length > 2 || items.some(r => r.text.length > 48))) return;
  const bases = labels.map(items => items[0]!.baseline);
  if (Math.max(...bases) - Math.min(...bases) > rowHeight * .2) return;
  return shapeRow('below', labels, 'column', 'space');
}

function chain({ nodes, arrow }: Group, runs: FigureRun[]) {
  if (nodes.some(node => node.links.size > 2)) return;
  const width = Math.max(...nodes.map(n => n.box[0])) - Math.min(...nodes.map(n => n.box[0]));
  const height = Math.max(...nodes.map(n => n.box[1])) - Math.min(...nodes.map(n => n.box[1]));
  const vertical = height > width;
  const ordered = [...nodes].sort(vertical ? byY : byX), i = vertical ? 1 : 0, j = vertical ? 0 : 1;
  const across = ordered.map(n => center(n.box, j));
  if (Math.max(...across) - Math.min(...across) > Math.min(...ordered.map(n => n.box[j + 2]! - n.box[j])) / 2
    || ordered.slice(1).some((n, k) => n.box[i] <= ordered[k]!.box[i + 2]! || !n.links.has(ordered[k]!))
    || ordered[0]!.links.size !== 1 || ordered.at(-1)!.links.size !== 1) return;
  if (arrow) {
    if (ordered.at(-1)!.next.size) ordered.reverse();
    if (ordered.slice(1).some((node, k) => !ordered[k]!.next.has(node))) return;
  }
  const rows = [shapeRow(arrow ? 'flow' : 'chain', ordered.map(n => n.labels), arrow ? 'arrow' : 'link')];
  if (vertical) {
    const first = nodes.reduce((a, b) => a.box[1] < b.box[1] ? a : b);
    const headers = runs.filter(r => first.box[1] >= r.bbox[3] && first.box[1] - r.bbox[3] < r.em
      && r.bbox[0] >= first.box[0] && r.bbox[2] <= first.box[2] && r.text.length < 64
      && Math.abs((r.bbox[0] + r.bbox[2]) / 2 - center(first.box, 0)) < .6 * r.em);
    if (headers.length === 1) rows.unshift(shapeRow('fragment', [headers], 'space'));
  }
  const below = !vertical && ordered.length >= 3 && columnNotes(ordered, runs);
  if (below) rows.push(below);
  return rows;
}

function branches({ nodes, arrow }: Group, runs: FigureRun[], shapes: PdfPageShapes) {
  if (nodes.length < 3 || arrow) return;
  const root = nodes.find(n => n.links.size === nodes.length - 1);
  const leaves = nodes.filter(n => n !== root).sort(byX);
  if (!root || leaves.some((n, i) => n.links.size !== 1 || n.box[1] < root.box[3]
    || i && n.box[0] <= leaves[i - 1]!.box[2])) return;
  const band = leaves.map(n => center(n.box, 1));
  if (Math.max(...band) - Math.min(...band) > Math.min(...leaves.map(n => n.box[3] - n.box[1])) * .4) return;
  const rows = [shapeRow('branches', [root.labels], 'space')];
  const frames = shapes.frames.filter(f => f.stroke && !f.fill && !contains(f.box, root.box))
    .map(({ box }) => ({ box, inside: leaves.filter(n => contains(box, n.box)) }))
    .filter(f => f.inside.length > 1 && f.inside.length < leaves.length);
  const frame = frames.length === 1 ? frames[0] : undefined;
  for (const [i, node] of leaves.entries()) {
    if (frame?.inside.includes(node)) {
      if (node !== frame.inside[0]) continue;
      rows.push(shapeRow(frame.inside.at(-1) === leaves.at(-1) ? 'endCluster' : 'cluster',
        frame.inside.map(n => n.labels), 'separate'));
    } else rows.push(shapeRow(i === leaves.length - 1 ? 'last' : 'child', [node.labels], 'space'));
  }
  if (frame && frame.inside.at(-1) === leaves.at(-1)) {
    const right = runs.filter(r => r.bbox[0] >= frame.box[2] && r.bbox[0] < frame.box[2] + r.em * 1.5
      && r.bbox[1] > frame.box[1] && r.bbox[3] < frame.box[3] && r.text.length < 48);
    if (right.length === 1) rows.push(shapeRow('right', [right], 'space'));
  }
  return rows;
}

export function connectedRows(shapes: PdfPageShapes, runs: FigureRun[], size: { width: number; height: number }) {
  const output: PositionedRow[][] = [];
  if (shapes.overflow || shapes.frames.length > 256 || shapes.lines.length > 512) return output;
  const nodes = nodesFor(shapes, runs, size);
  const levels = levelRows(nodes, shapes, runs);
  if (levels) output.push(levels);
  for (const group of components(nodes, shapes)) {
    const rows = chain(group, runs) ?? branches(group, runs, shapes);
    if (rows) output.push(rows);
  }
  return output;
}
