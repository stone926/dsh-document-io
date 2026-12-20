import { DocumentError, memoryFailure } from '../errors.js';
import { requireSharp } from '../image/sharp-runtime.js';
import { colorRefToCss, escapeXml, formatNum as num } from '../office/office-metafile-svg-shared.js';
import { encodeStaticPng, isPngOf } from '../office/office-static-png.js';
import { pathText } from './doc-drawing-path.js';
import type { DocDiagram, DocPrimitive } from './doc-drawing-geometry.js';

export interface DiagramRequest {
  diagram: DocDiagram;
  width: number;
  height: number;
  labels: Map<number, string>;
  pictures: Map<number, { image: Uint8Array; width: number; height: number }>;
}

const patterns = [[], [3, 1], [1, 1], [3, 1, 1, 1], [3, 1, 1, 1, 1, 1],
  [1, 3], [4, 3], [8, 3], [4, 3, 1, 3], [8, 3, 1, 3], [8, 3, 1, 3, 1, 3]];

function marker(x: number, y: number, u: number, v: number, end: number, pen: number, color: string) {
  const distance = Math.hypot(u - x, v - y);
  if (!distance) return '';
  const heading = Math.atan2(y - v, x - u) * 180 / Math.PI;
  const scale = Math.min(pen, distance / 8);
  const transform = `translate(${num(x)} ${num(y)}) rotate(${num(heading)}) scale(${num(scale)})`;
  let symbol: string;
  if (end === 4) symbol = '<circle cx="0" cy="0" r="1.7"/>';
  else if (end === 3) symbol = '<path d="M 0,0 -2,-1.8 -4,0 -2,1.8 Z"/>';
  else if (end === 5) symbol = `<path d="M -4,-2 0,0 -4,2" stroke="${color}" fill="none"/>`;
  else symbol = `<path d="M 0,0 -4,-1.7 ${end === 2 ? '-3,0 ' : ''}-4,1.7 Z"/>`;
  return `<g transform="${transform}" fill="${color}">${symbol}</g>`;
}

function caption(text: string, w: number, h: number, x: number, y: number, ink: string) {
  const segments = text.split(/([_^]\{[^{}]+\})/u);
  const parts = segments.map((part, index) => {
    const shift = index % 2 ? part.startsWith('_') ? 0.25 : -0.4 : 0;
    const value = shift ? part.slice(2, -1) : part;
    const scale = shift ? 0.7 : 1;
    const span = [...value].reduce((sum, c) => sum + (/^[a-zA-Z0-9 .]$/.test(c) ? 0.68 : 1), 0) * scale;
    return { shift, value, scale, span };
  });
  const size = Math.min(194, h * 0.50, w * 0.82 / parts.reduce((n, p) => n + p.span, 0));
  let previous = 0;
  const spans = parts.map(({ shift, value, scale }) => {
    if (!value) return '';
    const dy = (shift - previous) * size;
    previous = shift;
    return `<tspan dy="${num(dy)}" font-size="${num(size * scale)}">${escapeXml(value)}</tspan>`;
  }).join('');
  return `<text x="${num(x)}" y="${num(y + size * 0.33)}" xml:space="preserve" font-family="sans-serif" text-anchor="middle" fill="${ink}">${spans}</text>`;
}

// Keep short captions inside their own source rectangles. A point symbol
// underneath a transparent textbox remains visible even when the installed
// font is taller than the original one.
function captionCenter(item: DocPrimitive, diagram: DocDiagram, top: number, height: number) {
  const center = top + height / 2;
  if (item.kind !== 'textbox' && item.kind !== 'rect' || item.fill !== undefined || item.line) return center;
  const left = Math.min(item.bounds[0], item.bounds[2]), right = Math.max(item.bounds[0], item.bounds[2]);
  let low = top, high = top + height;
  for (const symbol of diagram.items) {
    if (symbol.kind !== 'ellipse' || symbol.fill === undefined || symbol.fill === 0xffffff) continue;
    const [x, y, x1, y1] = symbol.bounds;
    if (Math.max(x, x1) <= left || Math.min(x, x1) >= right ||
        Math.max(y, y1) <= top || Math.min(y, y1) >= top + height) continue;
    if ((y + y1) / 2 <= center) low = Math.max(low, y, y1);
    else high = Math.min(high, y, y1);
  }
  const inset = Math.min(130, height * 0.27);
  return high - low >= inset * 2 ? Math.max(low + inset, Math.min(center, high - inset)) : center;
}

function element(item: DocPrimitive, unit: number, input: DiagramRequest) {
  const [x, y, right, bottom] = item.bounds;
  const left = Math.min(x, right), top = Math.min(y, bottom), w = Math.abs(right - x), h = Math.abs(bottom - y);
  const rect = `x="${num(left)}" y="${num(top)}" width="${num(w)}" height="${num(h)}"`;
  const center = `cx="${num(left + w / 2)}" cy="${num(top + h / 2)}"`;
  const stroke = item.line;
  const pen = Math.max(unit, stroke?.width ?? 0);
  const color = stroke ? colorRefToCss(stroke.color) : 'none';
  const dash = patterns[stroke?.dash ?? 0]?.map(n => num(n * pen)).join(' ');
  const style = `stroke="${color}" stroke-width="${num(pen)}"${dash ? ` stroke-dasharray="${dash}"` : ''}`;
  const fill = item.fill === undefined ? 'none' : colorRefToCss(item.fill);
  if (item.kind === 'line') {
    if (!stroke) return '';
    return `<line x1="${num(x)}" y1="${num(y)}" x2="${num(right)}" y2="${num(bottom)}" ${style}/>`
      + (stroke.start ? marker(x, y, right, bottom, stroke.start, pen, color) : '')
      + (stroke.end ? marker(right, bottom, x, y, stroke.end, pen, color) : '');
  }
  const image = input.pictures.get(item.id);
  let content = '';
  const text = input.labels.get(item.id);
  if (image) {
    const flip = `translate(${num(x)} ${num(y)}) scale(${right < x ? -1 : 1} ${bottom < y ? -1 : 1})`;
    const bytes = Buffer.from(image.image.buffer, image.image.byteOffset, image.image.byteLength);
    if (!isPngOf(bytes, image.width, image.height)) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH',
      'The drawing frame does not contain its verified PNG.');
    let placement = `transform="${flip}" width="${num(w)}" height="${num(h)}" preserveAspectRatio="none"`;
    if (!item.picture) {
      const [l, t, r, b] = item.textInsets ?? [0, 0, 0, 0];
      const room = w - l - r, rows = h - t - b;
      if (room <= 0 || rows <= 0) throw new DocumentError('DOCUMENT_RENDER_FAILED', 'Equation insets exceed the text frame.');
      const sign = text ? Math.min(room / 4, rows / 2) : 0;
      placement = `x="${num(left + l + sign)}" y="${num(top + t)}" width="${num(room - sign)}" height="${num(rows)}" preserveAspectRatio="xMidYMid meet"`;
      if (text) content = caption(text, sign, rows, left + l + sign / 2, top + t + rows / 2, 'black');
    }
    content += `<image ${placement} xlink:href="data:image/png;base64,${bytes.toString('base64')}"/>`;
  }
  if (stroke || item.fill !== undefined) {
    const box = item.path ? `path d="${pathText(item.path, 3)}"`
      : item.kind === 'ellipse' ? `ellipse ${center} rx="${num(w / 2)}" ry="${num(h / 2)}"` : `rect ${rect}`;
    content += `<${box} ${style} fill="${fill}"/>`;
  }
  if (text && !image) {
    const lines = text.split('\n'), step = h / lines.length;
    for (const [i, line] of lines.entries()) if (line) {
      const centerY = lines.length === 1 ? captionCenter(item, input.diagram, top, h) : top + step * (i + 0.5);
      content += caption(line, w, step, left + w / 2, centerY, item.fill === 0 ? 'white' : 'black');
    }
  }
  return content;
}

export async function renderDocDiagram(input: DiagramRequest, maxPixels: number, maxBytes: number) {
  const { diagram, width, height } = input;
  if (width * height > maxPixels || width > 16384 || height > 16384) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'The requested drawing exceeds its image limits.', { stage: 'render' });
  }
  const pad = Math.max(diagram.width, diagram.height) / 40;
  const view = [-pad, -pad, diagram.width + pad * 2, diagram.height + pad * 2];
  const unit = view[2]! / width;
  // Only computed coordinates, escaped label text and verified PNGs enter the SVG.
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${width}" height="${height}" viewBox="${view.map(num).join(' ')}">`
    + diagram.items.map(item => element(item, unit, input)).join('') + '</svg>';
  const sharp = requireSharp({ stage: 'render' });
  try {
    return await encodeStaticPng(sharp(Buffer.from(svg), { limitInputPixels: maxPixels }).flatten({ background: '#fff' }),
      width, height, maxBytes);
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    throw memoryFailure(error) ?? new DocumentError('DOCUMENT_RENDER_FAILED', 'Source drawing geometry could not be rendered.');
  }
}
