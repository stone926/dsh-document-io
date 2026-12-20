import { binaryLineEnd } from '../office/binary-art.js';
import { relativePosition, type OfficeBox } from '../office/office-reading-order.js';
import { lineDescription } from '../office/shape-connections.js';
import { pairedArrows } from '../office/paired-arrows.js';
import { counted } from '../office/shape-labels.js';
import type { DocDiagram, DocPrimitive } from './doc-drawing-geometry.js';
import { axisGrid, gridStrokes, hatching, pathShape } from './doc-drawing-traces.js';

function lineDetails(item: DocPrimitive) {
  const head = binaryLineEnd(item.line?.start), tail = binaryLineEnd(item.line?.end);
  return lineDescription(item.bounds, head, tail);
}

function point(item: DocPrimitive) {
  const [x, y, u, v] = item.bounds;
  return { x: (x + u) / 2, y: (y + v) / 2, w: Math.abs(x - u), h: Math.abs(y - v), item };
}
type Mark = ReturnType<typeof point>;

function pair(first: Mark, other: Mark) {
  const { w, h, item } = first;
  const size = Math.max(w, h);
  if (Math.max(Math.abs(first.x - other.x), Math.abs(first.y - other.y)) > size * 0.06
    || item.line!.color !== other.item.line!.color || item.line!.width !== other.item.line!.width) return;
  if (!w && !other.h && Math.abs(h - other.w) <= size * 0.08 ||
     !h && !other.w && Math.abs(w - other.h) <= size * 0.08) return '+';
  const slant = ({ bounds: [x, y, x1, y1] }: DocPrimitive) => (x1 - x) * (y1 - y);
  if (Math.abs(w - h) <= size * 0.1 && Math.abs(w - other.w) <= size * 0.06 && Math.abs(h - other.h) <= size * 0.06
    && slant(item) * slant(other.item) < 0) return '×';
}

// Only co-centred, equal-sized stroke pairs with one unique partner
// contribute to a symbol. Isolated intersections stay separate lines.
function pairedMarks(diagram: DocDiagram, used: Set<DocPrimitive>) {
  const candidates = diagram.items.filter(item => item.kind === 'line' && !used.has(item)
    && item.line && !item.line.dash && !item.line.start && !item.line.end)
    .map(point).filter(p => p.w <= diagram.width / 7 && p.h <= diagram.height / 7 && p.w + p.h > 0);
  const partners = new Map<Mark, { other: Mark; symbol: string } | null>();
  for (const [i, first] of candidates.entries()) {
    for (let j = i + 1; j < candidates.length; j++) {
      const other = candidates[j]!, symbol = pair(first, other);
      if (!symbol) continue;
      partners.set(first, partners.has(first) ? null : { other, symbol });
      partners.set(other, partners.has(other) ? null : { other: first, symbol });
    }
  }
  const sets = new Map<string, Mark[]>(), paired = new Set<Mark>();
  for (const [mark, info] of partners) {
    if (!info || paired.has(mark) || partners.get(info.other)?.other !== mark) continue;
    paired.add(info.other);
    const marks = sets.get(info.symbol) ?? [];
    marks.push(mark);
    sets.set(info.symbol, marks);
  }
  const descriptions: string[] = [];
  for (const [symbol, centers] of sets) {
    if (centers.length < 2) continue;
    for (const mark of centers) {
      used.add(mark.item);
      used.add(partners.get(mark)!.other.item);
    }
    centers.sort((a, b) => a.x - b.x);
    const rows = new Set(centers.map(c => c.y)), cols = new Set(centers.map(c => c.x));
    if (rows.size > 1 && cols.size > 1 && rows.size * cols.size === centers.length
      && new Set(centers.map(m => m.x + '/' + m.y)).size === centers.length) {
      descriptions.push(`${symbol} marks in ${rows.size} rows × ${cols.size} columns`);
    } else {
      const rises = centers.every((p, i) => !i || p.y < centers[i - 1]!.y);
      const falls = centers.every((p, i) => !i || p.y > centers[i - 1]!.y);
      const trend = cols.size === centers.length && centers.length >= 3 && (rises || falls)
        ? ' (' + (rises ? 'rise' : 'fall') + ' left to right)' : '';
      descriptions.push(centers.length + ' ' + symbol + ' marks' + trend);
    }
  }
  return descriptions;
}

export function ellipse(item: DocPrimitive, diagram: DocDiagram) {
  const { w, h } = point(item);
  return w < diagram.width / 18 && h < diagram.height / 18 && item.fill !== undefined && item.fill !== 0xffffff
    && Math.abs(w - h) < Math.max(w, h) / 8 ? 'dot' : 'ellipse';
}

function location(item: DocPrimitive, diagram: DocDiagram) {
  const { w, h } = point(item);
  if (w > diagram.width / 2 && h > diagram.height / 2) return;
  const box: OfficeBox = w > diagram.width / 2 ? [0, item.bounds[1], diagram.width, item.bounds[3]]
    : h > diagram.height / 2 ? [item.bounds[0], 0, item.bounds[2], diagram.height] : item.bounds;
  return relativePosition(box, diagram);
}

function concentric(diagram: DocDiagram, used: Set<DocPrimitive>) {
  const rings = diagram.items.filter(item => item.kind === 'ellipse' && item.line && item.fill === undefined)
    .map(point).sort((a, b) => a.w - b.w);
  if (rings.length < 2 || rings.length > 12) return;
  const inner = rings[0]!;
  if (rings.some((p, i) => p.w <= 0 || Math.abs(p.w - p.h) > p.w * .02
    || Math.hypot(p.x - inner.x, p.y - inner.y) > inner.w * .025
    || i && p.w - rings[i - 1]!.w < 2 * p.item.line!.width)) return;
  for (const ring of rings) used.add(ring.item);
  const styles = rings.map(p => p.item.line!.dash ? 'dashed' : 'solid');
  const order = new Set(styles).size === 1 ? styles[0] : 'inner to outer · ' + styles.join(', ');
  const where = location(rings.at(-1)!.item, diagram);
  const detail = [where, order !== 'solid' && order].filter(Boolean).join(', ');
  return rings.length + ' concentric circles' + (detail ? ' (' + detail + ')' : '');
}

export function drawingSign(diagram: DocDiagram) {
  const pen = diagram.items[0]?.line;
  if (pen && diagram.items.length === 4 && diagram.items.every(i => i.kind === 'line' && !i.picture && !i.textBox
    && i.line && !i.line.dash && !i.line.start && !i.line.end && i.line.width === pen.width && i.line.color === pen.color)) {
    return pairedArrows(diagram.items.map(i => i.bounds));
  }
}

export function drawingMarks(diagram: DocDiagram, axes?: { horizontal: DocPrimitive; vertical: DocPrimitive }, shown?: ReadonlySet<DocPrimitive>) {
  const sign = !axes && drawingSign(diagram);
  if (sign) return { features: [sign], focus: [sign] };
  const grid = axes && axisGrid(diagram.items, axes) || gridStrokes(diagram.items);
  const used = grid?.strokes ?? new Set<DocPrimitive>();
  if (shown) for (const item of shown) used.add(item);
  const features = pairedMarks(diagram, used);
  const hatch = !axes && !grid && hatching(diagram.items, used);
  if (hatch) features.push(hatch);
  const rings = concentric(diagram, used);
  if (rings) features.unshift(rings);
  if (grid) features.unshift(grid.text);
  const horizontal = axes ? [axes.horizontal] : diagram.items.filter(i => i.kind === 'line' && i.line && lineDetails(i).horizontal);
  const groups = new Map<string, DocPrimitive[]>();
  const trends = new Map<string, string>();
  for (const item of diagram.items) {
    if (used.has(item) || item.picture || item.textBox || !item.line && item.fill === undefined
      || item === axes?.horizontal || item === axes?.vertical) continue;
    let kind: string;
    switch (item.kind) {
      case 'path': {
        const reading = pathShape(item, horizontal.length === 1 ? horizontal[0]!.bounds : undefined);
        kind = reading.text;
        if (axes && reading.short && !item.line?.dash) trends.set(kind, reading.short);
        break;
      }
      case 'line': {
        kind = lineDetails(item).text;
        const { w, h } = point(item);
        if (kind === 'slanted line' && Math.min(w, h) <= Math.max(w, h) * .01) {
          kind = w > h ? 'near-horizontal line' : 'near-vertical line';
        }
        if (kind.endsWith(' line') && w <= diagram.width / 8 && h <= diagram.height / 8) {
          kind = 'short ' + kind;
        }
        break;
      }
      case 'ellipse': kind = ellipse(item, diagram); break;
      case 'rect': kind = 'rectangle'; break;
      default: continue;
    }
    const name = (item.line?.dash ? 'dashed ' : '') + kind;
    const arr = groups.get(name) ?? [];
    arr.push(item);
    groups.set(name, arr);
  }
  const focus = features.slice();
  for (const [name, items] of groups) {
    const locations = items.map(item => location(item, diagram));
    const common = new Set(locations).size === 1 && locations[0];
    const short = name + (items.length > 1 ? ' ×' + items.length : '');
    const arrow = items[0]!.kind === 'line' && name.includes('arrow ');
    const located = (label: string, position?: string | false) => !position ? label
      : arrow ? label + ' (' + position + ')' : position + ' ' + label;
    if (items.length <= 2) features.push(...counted(locations.map(position => located(name, position))));
    else features.push(located(short, common));
    if (items[0]!.kind === 'path' && items.some(item => {
      const { w, h } = point(item);
      return w >= diagram.width / 3 || h >= diagram.height / 3;
    })) {
      const trend = items.length === 1 && trends.get(name);
      focus.push(trend && common && common !== 'center' ? common + ' ' + trend : trend || short);
    }
    else if (items.length >= 3 && (items[0]!.line?.end || items[0]!.line?.start || items[0]!.kind === 'ellipse')) focus.push(short);
    else if (!axes && arrow) focus.push(located(short, common));
  }
  return { features, focus };
}
