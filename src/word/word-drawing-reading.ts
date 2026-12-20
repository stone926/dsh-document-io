import type { DocDiagram, DocPrimitive } from '../doc/doc-drawing-geometry.js';
import { drawingMarks } from '../doc/doc-drawing-marks.js';
import { escapeLine } from '../line-escape.js';
import { readingRows, relativePosition } from '../office/office-reading-order.js';
import { counted, packed, quoted } from '../office/shape-labels.js';
import { displayRoute } from '../resource-uri.js';
import { stripInlineMarkup } from '../view/search-projection.js';
import { wordObjectPath } from './word-routes.js';

export function diagramCaption(text: string) {
  const source = text.replace(/<(sub|sup)>([^<>]*)<\/\1>/gu,
    (_, tag: string, content: string) => (tag === 'sub' ? '_{' : '^{') + content + '}');
  return source.split('\n').map(line => stripInlineMarkup(line, undefined, false, 'word').text.replace(/^#{1,6}\s+/u, '').trim()).join('\n');
}

function compact(text: string) {
  const plain = /^\$(?:\\(?:mathrm|text)\{([\p{L}\p{N} ]+)\}|([0-9]+))\$$/u.exec(text);
  const label = plain?.[1] ?? plain?.[2] ?? text;
  if (/^-?\d+(?:\.\d+)?$/u.test(label)) return label;
  if (/^\p{L}[_^]\{[\p{L}\d]+\}$/u.test(label)) return '$' + label + '$';
  return /^\$[^$]+\$$/u.test(label) ? label : quoted(label);
}

export function drawingLabelList(group: ReadonlyMap<number, string>, keepPosition: boolean) {
  const labels = [...group.values()].map(compact);
  const compressed = !keepPosition && labels.length > 8 ? counted(labels) : labels;
  return (labels.length - compressed.length >= 3 ? compressed : labels).join(', ');
}

type Frame = { x: number; y: number; item: DocPrimitive; label?: string };

function captionBands(frames: Frame[], diagram: DocDiagram) {
  // Use centres since adjacent text boxes and equation previews may have
  // very different heights. Never count a repeated label across two axes.
  const bands = (axis: 'x' | 'y') => readingRows(frames.map(({ x, y }) => {
    const [left, top] = axis === 'y' ? [x, y] : [y, x];
    return [left * 635, top * 635, left * 635, top * 635] as const;
  })).map(row => row.map(i => frames[i]!));
  const groups: { title: string; items: Frame[] }[] = [];
  const rows = bands('y'), columns = bands('x');
  const placed = new Set<Frame>(), singles = new Set(rows.flatMap(row => row.length === 1 ? row : []));
  for (const col of columns) {
    const first = col[0]!, last = col.at(-1)!;
    if (col.length < 3 || last.y - first.y < diagram.height / 3 || col.some(node => !singles.has(node))) continue;
    const position = relativePosition([first.x, 0, last.x, diagram.height], diagram);
    groups.push({ title: position + ' (top to bottom)', items: col });
    for (const item of col) placed.add(item);
  }
  for (const row of rows) {
    if (placed.has(row[0]!)) continue;
    const a = row[0]!, b = row.at(-1)!;
    const position = relativePosition([a.x, a.y, b.x, b.y], diagram) ?? 'label';
    const title = row.length === 1 ? position : position + ' (left to right)';
    groups.push({ title, items: row });
  }
  return groups;
}

function frameTitle(frame: Frame, detail: boolean) {
  const picture = frame.item.picture;
  const image = picture && displayRoute(wordObjectPath(picture) + '/image.png', 'read_image');
  if (frame.label && detail && image) return frame.label + ' (' + image + ')';
  return frame.label ?? (image && 'image ' + image) ?? 'label unverified';
}

export function schematicReading(diagram: DocDiagram, names: ReadonlyMap<number, string>, width: number) {
  const frames: Frame[] = [];
  for (const item of diagram.items) {
    const raw = names.get(item.id);
    if (!raw && !item.picture && !item.textBox) continue;
    const [l, t, r, b] = item.bounds;
    const label = raw && escapeLine(diagramCaption(raw).replaceAll('\n', ' / '));
    frames.push({ x: (l + r) / 2, y: (t + b) / 2, item, label: label ? compact(label) : undefined });
  }
  const { features, focus } = drawingMarks(diagram), lines: string[] = [], summary: string[] = [];
  const groups = captionBands(frames, diagram);
  let previous: string | undefined;
  for (const { title, items } of groups) {
    const frame = items[0]!;
    const fullWidth = items.length === 1 && frame.item.picture && Math.abs(frame.item.bounds[2] - frame.item.bounds[0]) > diagram.width * 0.95;
    packed(lines, (fullWidth ? 'full width' : title) + ' · ', items.map(f => frameTitle(f, true)), width, ', ');
    const parts = items.flatMap(f => f.label ? [f.label] : []);
    if (parts.length) {
      if (title === previous && items.length === 1) summary[summary.length - 1] += ', ' + parts[0]!;
      else summary.push(title.split(' (')[0] + ' ' + parts.join(', '));
    }
    previous = parts.length && items.length === 1 ? title : undefined;
  }
  packed(lines, 'Geometry · ', features, width);
  const geometry = features.join(' · ');
  const highlights = (geometry.length <= 72 ? features : focus).join(' · ');
  if (highlights && highlights.length <= 108) summary.unshift(highlights);
  const brief = summary.join(' · ');
  return { lines, brief, geometry };
}
