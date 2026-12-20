import type { DocDiagram } from '../doc/doc-drawing-geometry.js';
import type { CaptionFrame } from './word-drawing-axes.js';

type Segment = { left: number; right: number };
type Band = { y: number; spans: Segment[]; label?: CaptionFrame };

// Keep each band of a segmented line intact. A length refers to the full
// horizontal span of the row and is an estimate from geometry. An adjacent
// label requires a unique row at the vertical centre of its frame.
export function segmentBands(diagram: DocDiagram, frames: CaptionFrame[]) {
  if (diagram.items.length > 512) return;
  const rows = new Map<number, Band>();
  let style: string | undefined, occupied = 0;
  for (const { kind, bounds: [x, y, u, v], line } of diagram.items) {
    if (kind === 'image' || kind === 'textbox') { occupied++; continue; }
    if (kind !== 'line' || !line || y !== v || x === u || line.dash || line.start || line.end) return;
    const key = line.color + '/' + line.width;
    if (style && key !== style) return;
    style = key;
    const row: Band = rows.get(y) ?? { y, spans: [] };
    row.spans.push({ left: Math.min(x, u), right: Math.max(x, u) });
    rows.set(y, row);
  }
  if (rows.size < 3 || rows.size > 16 || occupied !== frames.length) return;
  const bands = [...rows.values()].sort((a, b) => a.y - b.y);
  if (bands.every(b => b.spans.length === bands[0]!.spans.length)) return;
  const first = bands[0]!, last = bands.at(-1)!;
  const gap = Math.min(...bands.slice(1).map((row, i) => row.y - bands[i]!.y));
  if (gap < diagram.height * .03) return;
  for (const row of bands) {
    row.spans.sort((a, b) => a.left - b.left);
    if (row.spans.some((s, i) => i > 0 && s.left <= row.spans[i - 1]!.right)) return;
  }
  const left = first.spans[0]!.left, right = first.spans.at(-1)!.right;
  const span = right - left, tolerance = span / 200;
  if (span < diagram.width * .45 || bands.some(b => Math.abs(b.spans[0]!.left - left) > tolerance
    || Math.abs(b.spans.at(-1)!.right - right) > tolerance)) return;
  const below: CaptionFrame[] = [];
  for (const frame of frames) {
    if (!frame.label) return;
    if (frame.y > last.y + gap * .4 && /^[…⋯. ]+$/u.test(frame.text ?? '')) { below.push(frame); continue; }
    const [x, , u] = frame.item.bounds;
    if (Math.min(x, u) < right - tolerance && Math.max(x, u) > left + tolerance) return;
    const row = bands.find(b => Math.abs(b.y - frame.y) <= gap * .25);
    if (!row || row.label) return;
    row.label = frame;
  }
  below.sort((a, b) => a.x - b.x);
  const widths = bands.map(({ spans }) => {
    const denominator = Math.round(span / (spans[0]!.right - spans[0]!.left));
    if (denominator < 1 || denominator > 128 || spans.some(s => Math.abs((s.right - s.left) * denominator / span - 1) > .015)) return;
    return denominator;
  });
  const scaled = widths.every(Boolean);
  const title = 'Horizontal segments ↓' + (scaled ? ' (count × approximate share of span)' : '');
  const values = bands.map(({ spans, label }, i) => ({
    text: String(spans.length) + (scaled ? ' × ' + (widths[i] === 1 ? '1' : '1/' + widths[i]) : ''), label,
  }));
  return { title, values, below };
}
