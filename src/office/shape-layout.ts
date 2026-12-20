import displayWidth from 'string-width';
import { quoted } from './shape-labels.js';
import type { ShapeNode } from './shape-graph.js';
import type { OfficeBox } from './office-reading-order.js';

const pt = 12700;
export type Placed = ShapeNode & { box: OfficeBox };
export const midX = (n: Placed) => (n.box[0] + n.box[2]) / 2;
export const midY = (n: Placed) => (n.box[1] + n.box[3]) / 2;
export function placed(n: ShapeNode): n is Placed {
  return !!n.box && n.box[2] > n.box[0] && n.box[3] > n.box[1];
}

export function nearbyText(bound: ShapeNode[], independent: ShapeNode[]) {
  const boxes = bound.filter(placed);
  const peers = new Set(bound.map(n => n.group).filter(Boolean));
  let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity;
  for (const { box } of boxes) {
    left = Math.min(left, box[0]);
    top = Math.min(top, box[1]);
    right = Math.max(right, box[2]);
    bottom = Math.max(bottom, box[3]);
  }
  return independent.filter(n => {
    if (!n.text || n.title || n.text.length > 72 || n.text.includes('\n')) return false;
    if (n.group && peers.has(n.group)) return true;
    if (!placed(n) || !boxes.length) return n.text.length <= 16 && !n.box;
    const short = n.text.length <= 7;
    const reach = (short ? 40 : 16) * pt;
    return n.box[2] >= left - reach && n.box[0] <= right + reach && n.box[3] >= top - 7 * pt && (n.box[1] <= bottom + 7 * pt || midY(n) <= bottom + (n.geometry === 'pic' ? 24 : 16) * pt)
      && n.box[2] - n.box[0] <= Math.max(110 * pt, (right - left) * .72)
      && n.box[3] - n.box[1] <= 70 * pt;
  });
}

export interface PositionedLabel {
  x: number;
  y: number;
  text: string;
}

// The layout represents the order and approximate separation of labels,
// not the identity or direction of a connecting line. A collision that
// would materially displace a label causes the whole layout to fall back.
export function bands<T extends { x: number; y: number }>(labels: T[], tolerance: number) {
  const rows: T[][] = [];
  for (const label of labels.slice().sort((a, b) => a.y - b.y || a.x - b.x)) {
    const last = rows.at(-1);
    if (last && label.y - last[0]!.y <= tolerance) last.push(label);
    else rows.push([label]);
  }
  return rows.map(row => row.sort((a, b) => a.x - b.x));
}

export function labelRows(rows: PositionedLabel[][], width: number) {
  const labels = rows.flat();
  if (!labels.length || labels.length > 128 || width < 28) return;
  if (rows.length < 2 || rows.length > 32) return;
  const min = Math.min(...labels.map(l => l.x)), max = Math.max(...labels.map(l => l.x));
  if (!(min < max)) return;
  const space = Math.min(76, width - 4) - Math.max(...labels.map(l => displayWidth(l.text)));
  if (space < 16) return;
  const lines: string[] = [];
  for (const row of rows) {
    let line = '', next = 0;
    for (const { x, text } of row) {
      const size = displayWidth(text);
      const at = Math.round((x - min) * space / (max - min) + (width - space > 8 ? 3 : 1) - size / 2);
      if (line && next > at + 3) return;
      const start = Math.max(next, at);
      line += ' '.repeat(start - next + Number(!!line)) + text;
      next = start + size + 1;
    }
    if (next > width || line.length > width) return;
    lines.push(line);
  }
  return lines;
}

export function nodeLayout(members: ShapeNode[], nearby: ShapeNode[], other: ShapeNode[], width: number) {
  if (members.length < 6 || members.length > 64 || !members.every(placed)
      || !members.every(n => n.geometry === 'ellipse' || n.geometry === 'flowChartConnector')
      || members.some(n => n.hidden || n.text && !/^[\p{L}\d]{1,6}$/u.test(n.text))
      || members.filter(n => n.text).length > members.length / 3) return;
  const loose = nearby.filter(placed).filter(n => n.text && /^[\p{L}\d+…−-]{1,6}$/u.test(n.text) && !n.hidden);
  if (loose.length < 5 || loose.length + members.length > 100) return;
  const peers = other.length > 256 ? [] : other.filter(placed).filter(n => !n.hidden && !n.text && !n.range && members.some(m =>
    m.geometry === n.geometry && (m.group === n.group || Math.abs(midX(m) - midX(n)) <= 25 * pt && Math.abs(midY(m) - midY(n)) <= 50 * pt)
    && Math.abs((n.box[3] - n.box[1]) - (m.box[3] - m.box[1])) <= 3 * pt
    && Math.abs((n.box[2] - n.box[0]) - (m.box[2] - m.box[0])) <= 3 * pt));
  const keys = new Map<number, string>();
  const active = new Set(members);
  const labels = [...members, ...loose, ...peers].map(n => ({ x: midX(n), y: midY(n), n }));
  const rows = bands(labels, 6 * pt).map(row => row.map(({ x, y, n }) => {
    if (!active.has(n)) return { x, y, text: n.text ? quoted(n.text) : '○' };
    const key = 'n' + (keys.size + 1);
    keys.set(n.id, key);
    return { x, y, text: key + (n.text ? '(' + n.text + ')' : '') };
  }));
  if (keys.size !== members.length) return;
  const body = labelRows(rows, width);
  if (!body || body.length * 2 > labels.length) return;
  const head = peers.length ? '[Node layout · ○ unbound · quoted text independent]' : '[Node layout · ellipses · quoted text is independent]';
  return { keys, lines: [head, '```text', ...body, '```'], loose };
}
