import type { DocDiagram } from '../doc/doc-drawing-geometry.js';
import { drawingMarks } from '../doc/doc-drawing-marks.js';
import { escapeLine } from '../line-escape.js';
import { readingRows, relativePosition } from '../office/office-reading-order.js';
import { counted, packed, quoted } from '../office/shape-labels.js';
import { displayRoute } from '../resource-uri.js';
import { stripInlineMarkup } from '../view/search-projection.js';
import { wordObjectPath } from './word-routes.js';
import type { WordObject } from './word-types.js';
import type { VmlLayout } from './word-vml-layout.js';
import { drawingAxes, type CaptionFrame as Frame } from './word-drawing-axes.js';
import { drawingPanels } from './word-drawing-panels.js';
import { plottedPoints } from './word-drawing-plots.js';
import { segmentBands } from './word-drawing-bands.js';

export function drawingLayout(object: WordObject) {
  return (object.attributes.vectorLayout ?? object.attributes.binaryDiagram) as VmlLayout | undefined;
}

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

function drawingFrames(diagram: DocDiagram, names: ReadonlyMap<number, string>) {
  const frames: Frame[] = [];
  for (const item of diagram.items) {
    const raw = names.get(item.id);
    if (!raw && !item.picture && !item.textBox) continue;
    const [l, t, r, b] = item.bounds;
    const text = raw && escapeLine(diagramCaption(raw).replace(/(?<!\/)\n/gu, ' / ').replaceAll('\n', ' ')
      .replace(/^(\p{L}) +([_^]\{[\p{L}\d]+\})$/u, '$1$2'));
    frames.push({ x: (l + r) / 2, y: (t + b) / 2, item, text, label: text ? compact(text) : undefined });
  }
  return frames;
}

function panelReading(diagram: DocDiagram, frames: Frame[], width: number) {
  const pair = drawingAxes(diagram, frames);
  const plot = pair && plottedPoints(diagram, pair, frames);
  const axes = pair && (pair.scaled || plot) ? pair : undefined;
  const { features, focus } = drawingMarks(diagram, axes?.axes, plot?.shown), lines: string[] = [], summary: string[] = [];
  const used = new Set(axes?.used);
  const titles = frames.filter(f => !f.item.picture && f.y > diagram.height * .75 && /^(?:图|圖|Fig\.?|Figure)\s*\d{1,3}$/iu.test(f.text ?? ''));
  if (titles.length === 1) {
    used.add(titles[0]!);
    summary.push(titles[0]!.text!);
    lines.push('[' + titles[0]!.text + ']');
  }
  if (axes) {
    packed(lines, 'Axis labels by position · ', axes.lines, width);
    summary.push(...axes.lines);
  }
  if (plot) {
    for (const label of plot.labels) used.add(label);
    lines.push('Points · ' + plot.text);
    summary.push(plot.text);
  }
  const beforeLabels = summary.length;
  const remaining = frames.filter(f => !used.has(f));
  const names = axes && remaining.length >= 2 && remaining.every(f => f.text && /^\p{L}$/u.test(f.text) && !f.item.picture)
    ? [...remaining].sort((a, b) => a.x - b.x) : [];
  const ordered = names.length && names.every((f, i) => !i || f.x - names[i - 1]!.x > diagram.width * .06);
  if (ordered) summary.push('left to right ' + names.map(f => f.label).join(', '));
  const dots = remaining.filter(f => !f.item.picture && f.text === '·');
  if (dots.length >= 3) summary.push('"·" ×' + dots.length);
  const groups = captionBands(remaining, diagram);
  let previous: string | undefined;
  for (const { title, items } of groups) {
    const frame = items[0]!;
    const fullWidth = items.length === 1 && frame.item.picture && Math.abs(frame.item.bounds[2] - frame.item.bounds[0]) > diagram.width * 0.95;
    packed(lines, (fullWidth ? 'full width' : title) + ' · ', items.map(f => frameTitle(f, true)), width, ', ');
    const parts = items.flatMap(f => !ordered && f.label && !(dots.length >= 3 && f.text === '·') ? [f.label] : []);
    if (parts.length) {
      if (title === previous && items.length === 1) summary[summary.length - 1] += ', ' + parts[0]!;
      else summary.push(title.split(' (')[0] + ' ' + parts.join(', '));
    }
    previous = parts.length && items.length === 1 ? title : undefined;
  }
  packed(lines, 'Geometry · ', features, width);
  const geometry = features.join(' · ');
  const highlights = (axes && (plot?.shown.size || focus.length) ? focus : geometry.length <= 72 ? features : focus).join(' · ');
  if (highlights && highlights.length <= 108) summary.splice(beforeLabels, 0, highlights);
  const brief = summary.join(' · ');
  return { lines, brief, geometry, summary };
}

export function schematicReading(diagram: VmlLayout, names: ReadonlyMap<number, string>, width: number) {
  const frames = drawingFrames(diagram, names);
  const bands = !diagram.partial && segmentBands(diagram, frames);
  if (bands) {
    const describe = (detail: boolean) => {
      const lines = [bands.title];
      for (const { text, label } of bands.values) {
        lines.push(text + (label ? ' · ' + frameTitle(label, detail) : ''));
      }
      if (bands.below.length) packed(lines, 'bottom · ', bands.below.map(f => frameTitle(f, detail)), width, ', ');
      return lines;
    };
    const summary = describe(false), geometry = bands.title + ' · ' + bands.values.map(v => v.text).join(' / ');
    return { lines: describe(true), summary, geometry, brief: summary.join(' · '), panels: true };
  }
  const panels = !diagram.partial && drawingPanels(diagram, frames);
  if (!panels) return { ...panelReading(diagram, frames, width), panels: false };
  const lines: string[] = [], summary: string[] = [], details: string[] = [];
  for (const panel of panels) {
    const reading = panelReading(panel.diagram, drawingFrames(panel.diagram, names), width);
    lines.push('[' + panel.caption + ']', ...reading.lines);
    if (reading.summary.length) packed(summary, panel.caption + ' · ', reading.summary, Math.min(width, 160));
    else summary.push(panel.caption);
    details.push([panel.caption, reading.geometry].filter(Boolean).join(' · '));
  }
  return { lines, brief: summary.join(' · '), summary, geometry: details.join(' · '), panels: true };
}
