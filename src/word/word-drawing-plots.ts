import { ellipse } from '../doc/doc-drawing-marks.js';
import type { DocDiagram, DocPrimitive } from '../doc/doc-drawing-geometry.js';
import type { OfficeBox } from '../office/office-reading-order.js';
import { lineDescription } from '../office/shape-connections.js';
import { directed, type CaptionFrame, type drawingAxes } from './word-drawing-axes.js';

type Axes = NonNullable<ReturnType<typeof drawingAxes>>;
type Dot = { item: DocPrimitive; x: number; y: number; r: number };
function dot(item: DocPrimitive): Dot {
  const [x, y, u, v] = item.bounds;
  return { item, x: (x + u) / 2, y: (y + v) / 2, r: Math.min(Math.abs(x - u), Math.abs(y - v)) / 2 };
}

function onStroke(p: Omit<Dot, 'item'>, line: DocPrimitive) {
  const [x, y, u, v] = line.bounds;
  const dx = u - x, dy = v - y;
  const length = Math.hypot(dx, dy);
  if (!length) return false;
  const d = ((p.x - x) * dx + (p.y - y) * dy) / length;
  const tolerance = p.r + line.line!.width / 2;
  return d >= -tolerance && d <= length + tolerance && Math.abs((p.x - x) * dy - (p.y - y) * dx) <= tolerance * length;
}

function adjacent(p: Dot, label: CaptionFrame) {
  const [l, t, r, b] = label.item.bounds;
  const dx = Math.max(0, Math.min(l, r) - p.x, p.x - Math.max(l, r));
  const dy = Math.max(0, Math.min(t, b) - p.y, p.y - Math.max(t, b));
  return Math.hypot(dx, dy) <= 1.5 * p.r && Math.hypot(p.x - label.x, p.y - label.y) <= p.r * 10;
}

function overlay(arrow: OfficeBox, segment: DocPrimitive) {
  const [x, y, u, v] = arrow;
  const size = Math.hypot(u - x, v - y);
  if (!size) return false;
  const r = segment.line!.width / 2;
  // Both ends of the visible direction marker must lie on the same
  // solid segment between the dots.
  return onStroke({ x, y, r }, segment) && onStroke({ x: u, y: v, r }, segment);
}

export function plottedPoints(diagram: DocDiagram, axes: Axes, labels: CaptionFrame[]) {
  const dots = diagram.items.filter(item => item.kind === 'ellipse' && ellipse(item, diagram) === 'dot').map(dot).sort((a, b) => a.x - b.x);
  const { left, right, bottom, top } = axes.axes;
  if (dots.length < 3 || dots.length > 64 || dots.some((p, i) => p.x < left || p.x > right || p.y < top || p.y > bottom
    || i && p.x - dots[i - 1]!.x <= p.r * 2)) return;
  const solid = diagram.items.filter(item => item.kind === 'line' && item.line && !item.line.dash
    && !item.line.start && !item.line.end);
  const shown = new Set(dots.map(d => d.item));
  if (axes.scaled) {
    const candidates = solid.filter(line => dots.every(d => onStroke(d, line)));
    if (candidates.length !== 1) return;
    const rises = dots.every((p, i) => !i || dots[i - 1]!.y - p.y > p.r * 2);
    const falls = dots.every((p, i) => !i || p.y - dots[i - 1]!.y > p.r * 2);
    if (!rises && !falls) return;
    shown.add(candidates[0]!);
    return { shown, labels: [], text: dots.length + ' dots along a ' + (rises ? 'rising' : 'falling') + ' line' };
  }

  const names: CaptionFrame[] = [];
  const arrows = diagram.items.filter(i => i !== axes.axes.horizontal && i !== axes.axes.vertical && directed(i));
  if (arrows.length !== dots.length - 1 || solid.length !== dots.length - 1) return;
  const trace: string[] = [];
  for (const [i, p] of dots.entries()) {
    const matches = labels.filter(f => !axes.used.has(f) && /^\p{L}$/u.test(f.text ?? '') && adjacent(p, f));
    if (matches.length !== 1 || names.some(n => n.text === matches[0]!.text)) return;
    names.push(matches[0]!);
    if (i) {
      const prev = dots[i - 1]!;
      const segments = solid.filter(s => {
        const [x, y, u, v] = s.bounds;
        const [a, b] = x < u ? [prev, p] : [p, prev];
        return Math.hypot(x - a.x, y - a.y) <= a.r + s.line!.width && Math.hypot(u - b.x, v - b.y) <= b.r + s.line!.width;
      });
      if (segments.length !== 1) return;
      const segment = segments[0]!;
      const markers = arrows.filter(a => overlay(directed(a)!, segment));
      if (markers.length !== 1 || shown.has(markers[0]!) || shown.has(segment)) return;
      const arrow = directed(markers[0]!)!;
      if (arrow[2] <= arrow[0]) return;
      shown.add(segment);
      shown.add(markers[0]!);
      trace.push(lineDescription(arrow, undefined, 'arrow').arrow!);
    }
    trace.push(matches[0]!.text!);
  }
  return { shown, labels: names, text: 'path by position · ' + trace.join(' ') };
}
