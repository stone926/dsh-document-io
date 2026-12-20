import { binaryLineEnd } from '../office/binary-art.js';
import { arrowRelation } from '../office/shape-graph.js';
import type { DocDiagram, DocPrimitive } from '../doc/doc-drawing-geometry.js';
import type { OfficeBox } from '../office/office-reading-order.js';

export interface CaptionFrame { x: number; y: number; item: DocPrimitive; text?: string; label?: string }

export function directed(item: DocPrimitive): OfficeBox | undefined {
  if (item.kind !== 'line' || !item.line || item.line.dash) return;
  const relation = arrowRelation(binaryLineEnd(item.line.start), binaryLineEnd(item.line.end));
  if (relation === '->') return item.bounds;
  const [x, y, u, v] = item.bounds;
  if (relation === '<-') return [u, v, x, y];
}

function arrowPair(drawing: DocDiagram) {
  const xAxes: { item: DocPrimitive; box: OfficeBox }[] = [], yAxes: typeof xAxes = [];
  for (const item of drawing.items) {
    const box = directed(item);
    if (!box) continue;
    const [x, y, u, v] = box;
    if (v === y && u - x >= drawing.width * .3) xAxes.push({ item, box });
    if (u === x && y - v >= drawing.height * .3) yAxes.push({ item, box });
  }
  if (xAxes.length !== 1 || yAxes.length !== 1) return;
  const horizontal = xAxes[0]!, vertical = yAxes[0]!;
  const [left, y, right] = horizontal.box, [x, bottom, , top] = vertical.box;
  const slack = Math.min(right - left, bottom - top) * .02;
  if (x < left - slack || x > right + slack || y < top - slack || y > bottom + slack) return;
  return { x, y, left, right, top, bottom, horizontal: horizontal.item, vertical: vertical.item };
}

function labelAtTip(labels: CaptionFrame[], x: number, y: number, unit: number) {
  const nearby = labels.filter(frame => {
    if (!frame.text || frame.text.length > 28 || frame.item.picture
      || !/^\p{L}(?:[_^]\{[\p{L}\d]+\})?(?:\s*\/\s*[\p{L}\d·()×^{}+\-−/]+)?$/u.test(frame.text)) return false;
    const [l, t, r, b] = frame.item.bounds;
    const dx = Math.max(0, Math.min(l, r) - x, x - Math.max(l, r));
    const dy = Math.max(0, Math.min(t, b) - y, y - Math.max(t, b));
    return Math.hypot(dx, dy) <= unit * .06 && Math.hypot(frame.x - x, frame.y - y) <= unit * .2;
  });
  if (nearby.length === 1) return nearby[0];
  const units = nearby.filter(f => f.text?.includes('/'));
  if (units.length === 1 && nearby.every(f => f === units[0]
    || labels.some(other => /^[-−－–]/u.test(other.text ?? '') && other.text!.slice(1) === f.text))) return units[0];
}

const numeric = /^[-−－–+]?\d+(?:\.\d+)?$/u;
const number = (text: string) => Number(text.replace(/^[−－–]/u, '-'));

function scale(labels: CaptionFrame[], horizontal: boolean, tolerance: number) {
  if (labels.length < 2) return;
  const along = (f: CaptionFrame) => horizontal ? f.x : -f.y;
  const normal = labels.map(f => horizontal ? f.y : f.x);
  if (Math.max(...normal) - Math.min(...normal) > tolerance) {
    const i = horizontal ? 1 : 0;
    const from = labels.map(({ item: { bounds: b } }) => Math.min(b[i], b[i + 2]!));
    const to = labels.map(({ item: { bounds: b } }) => Math.max(b[i], b[i + 2]!));
    if (Math.max(...from) > Math.min(...to) || Math.max(...normal) - Math.min(...normal) > tolerance * 1.5) return;
  }
  labels.sort((a, b) => along(a) - along(b));
  if (labels.some((f, i) => i && along(f) - along(labels[i - 1]!) < tolerance / 4)) return;
  const values = labels.map(f => f.text!);
  if (values.every(v => numeric.test(v))) {
    if (values.every((v, i) => !i || number(v) > number(values[i - 1]!))) return labels;
  } else if (!horizontal && values.length === 3 && values[1] === '0'
    && /^[-−－–]/u.test(values[0]!) && values[0]!.slice(1) === values[2]) return labels;
}

// The positions of the labels, not their XML stacking order, determine
// the scale. No tick is interpolated and no point is assigned a value.
export function drawingAxes(drawing: DocDiagram, labels: CaptionFrame[]) {
  const axes = arrowPair(drawing);
  if (!axes) return;
  const { x, y, left, right, top, bottom } = axes;
  const unit = Math.min(drawing.width, drawing.height);
  const h = labelAtTip(labels, right, y, unit), v = labelAtTip(labels, x, top, unit);
  if (!h || !v || h === v) return;
  const candidates = labels.filter(f => !!f.text && f !== h && f !== v && !f.item.picture);
  const vertical = scale(candidates.filter(f => f.y >= top && f.y <= bottom + .02 * unit
    && x - f.x >= -.02 * unit && x - f.x <= .13 * unit
    && (numeric.test(f.text!) || /^[-−－–]?\p{L}_\{\p{L}\}$/u.test(f.text!))), false, .065 * unit);
  const horizontal = scale(candidates.filter(f => f.x >= left && f.x <= right && f.y >= y - .01 * unit
    && f.y <= y + .15 * unit && !vertical?.includes(f) && numeric.test(f.text!)), true, .05 * unit);
  if (!!horizontal !== !!vertical) return;
  const used = new Set([h, v, ...(horizontal ?? []), ...(vertical ?? [])]);
  const format = (label: CaptionFrame) => /[_^]/u.test(label.text!) ? '$' + label.text!.replace(/^[－–−]/u, '-') + '$' : label.text;
  const lines = [format(h) + ' →' + (horizontal ? ' ' + horizontal.map(format).join(', ') : ''),
    format(v) + ' ↑' + (vertical ? ' ' + vertical.map(format).join(', ') : '')];
  return { lines, used, axes, scaled: !!horizontal };
}
