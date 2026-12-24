import { colorWord } from '../font/font-theme.js';
import { binaryLineEnd, lineEndIndex } from '../office/binary-art.js';
import { lineDescription } from '../office/shape-connections.js';
import { counted } from '../office/shape-labels.js';
import { A, child, get, xmlInteger } from '../pptx/pptx-xml.js';
import { MARKUP_COMPATIBILITY, VML_NAMESPACE } from './word-graph-builder.js';
import { isWord } from './word-package.js';
import { points, vmlColor, vmlLine, vmlOff, vmlShapeType, vmlStyle, VML_WORD_NAMESPACE } from './word-vml.js';
import { attr, someNode, type XmlNode } from './word-xml.js';
import type { Segment } from './word-projection-core.js';
import { WPS } from './word-canvas.js';

const on = (value?: string) => value === '1' || value === 'true';
const EMU_PER_POINT = 12700;
const EMU_PER_TWIP = EMU_PER_POINT / 20;

// Word rounds the enclosing extent to a twip. A zero dimension still
// needs an exact zero in both descriptions of the stroke.
function extentMatches(actual: number, outer?: number) {
  return outer !== undefined && outer >= 0 && (actual === 0 || outer === 0
    ? actual === outer : Math.abs(actual - outer) <= EMU_PER_TWIP / 2);
}

function shape(name: string, width: number, height: number, rgb?: string, dashed = false) {
  if (!(width > 0 || height > 0)) return;
  let color = rgb && colorWord(rgb);
  if (rgb && !color) return;
  if (color === 'white' && rgb?.toLowerCase() !== 'ffffff') color = 'light gray';
  if (name === 'rectangle' && Math.min(width, height) <= 2 && Math.max(width, height) >= 30 * Math.min(width, height)) {
    name = width > height ? 'horizontal line' : 'vertical line';
  }
  return { width, height, label: [(name === 'rectangle' || color !== 'black') && color, dashed && 'dashed', name].filter(Boolean).join(' ') };
}

function vml(node: XmlNode, paired: boolean) {
  const [owner, extra] = node.children;
  if (!owner || extra || owner.ns !== VML_NAMESPACE) return;
  const connector = paired && owner.local === 'shape' && vmlShapeType(owner) === '32' && !get(owner, 'path');
  if (!connector && attr(owner, 'type')) return;
  const style = vmlStyle(owner);
  if (Number(style.get('rotation') ?? 0) !== 0 || style.get('visibility') === 'hidden' || style.get('display') === 'none'
    || Number(style.get('mso-width-percent') ?? 0) !== 0 || Number(style.get('mso-height-percent') ?? 0) !== 0) return;
  const children = owner.children.filter(n => !(n.ns === VML_WORD_NAMESPACE && n.local === 'wrap' && !n.children.length && !n.text.trim()));
  if (owner.local === 'rect' && vmlOff(get(owner, 'stroked')) && !vmlOff(get(owner, 'filled')) && !children.length
    && !get(owner, 'opacity') && !style.has('opacity')) {
    const rgb = vmlColor(get(owner, 'fillcolor'))?.toString(16).padStart(6, '0');
    const w = points(style.get('width')), h = points(style.get('height'));
    if (rgb && w && h && w > 0 && h > 0) return shape('rectangle', w, h, rgb);
    return;
  }
  if (!connector && owner.local !== 'line' || children.some(n => n.local !== 'stroke' || n.ns !== VML_NAMESPACE || n.children.length)) return;
  const line = vmlLine(owner, true);
  if (!line) return;
  const [x, y, u, v] = line.bounds;
  const rgb = /^#([a-f0-9]{6})$/iu.exec(line.color ?? '')?.[1];
  if (!rgb && line.color && !/^(?:black|windowText)(?: \[\d+\])?$/iu.test(line.color)) return;
  const { text } = lineDescription(line.bounds, binaryLineEnd(line.start), binaryLineEnd(line.end));
  return shape(text, Math.abs(u - x), Math.abs(v - y), rgb, line.dashed);
}

function drawingML(node: XmlNode) {
  const [frame, extra] = node.children;
  if (!frame || extra || !['anchor', 'inline'].includes(frame.local)) return;
  const payload = child(child(frame, A, 'graphic'), A, 'graphicData');
  const object = child(payload, WPS, 'wsp');
  if (!object || payload?.children.length !== 1 || child(object, WPS, 'txbx') || child(object, WPS, 'linkedTxbx')) return;
  const properties = child(object, WPS, 'spPr'), transform = child(properties, A, 'xfrm');
  const size = child(transform, A, 'ext'), extent = child(frame, frame.ns, 'extent');
  const w = xmlInteger(get(size, 'cx')), h = xmlInteger(get(size, 'cy'));
  if (w === undefined || h === undefined || w < 0 || h < 0 || Number(get(transform, 'rot') ?? 0) !== 0
    || extent && (!extentMatches(w, xmlInteger(get(extent, 'cx'))) || !extentMatches(h, xmlInteger(get(extent, 'cy'))))) return;
  const geometry = get(child(properties, A, 'prstGeom'), 'prst');
  const pen = child(properties, A, 'ln');
  if (geometry === 'rect' && w && h && child(pen, A, 'noFill')) {
    const fill = child(child(properties, A, 'solidFill'), A, 'srgbClr');
    const rgb = get(fill, 'val');
    if (rgb && !fill?.children.length) return shape('rectangle', w / EMU_PER_POINT, h / EMU_PER_POINT, rgb);
    return;
  }
  if (geometry !== 'line' && geometry !== 'straightConnector1' || !pen || child(object, WPS, 'cNvCnPr')?.children.length || get(pen, 'w') === '0'
    || pen.children.some(c => !['solidFill', 'headEnd', 'tailEnd', 'prstDash', 'round', 'bevel', 'miter'].includes(c.local))) return;
  const fill = child(pen, A, 'solidFill')?.children[0];
  if (fill?.children.length || fill && fill.local !== 'srgbClr' && !['tx1', 'windowText'].includes(get(fill, 'val') ?? '')) return;
  const dx = on(get(transform, 'flipH')) ? -w : w, dy = on(get(transform, 'flipV')) ? -h : h;
  const ends = ['headEnd', 'tailEnd'].map(n => get(child(pen, A, n), 'type') ?? 'none');
  if (ends.some(e => lineEndIndex(e) < 0)) return;
  const { text } = lineDescription([0, 0, dx, dy], ends[0], ends[1]);
  const dash = (get(child(pen, A, 'prstDash'), 'val') ?? 'solid') !== 'solid';
  return shape(text, w / EMU_PER_POINT, h / EMU_PER_POINT, fill?.local === 'srgbClr' ? get(fill, 'val') : undefined, dash);
}

// The VML and DrawingML branches of an alternate may describe different
// content. Compare the actual primitive, direction and dimensions before
// replacing an image invitation with a short geometric description.
export function simpleShape(node: XmlNode, carriesContent: (n: XmlNode) => boolean) {
  const alternate = node.parent?.parent;
  const paired = alternate?.ns === MARKUP_COMPATIBILITY && alternate.local === 'AlternateContent';
  const own = (el: XmlNode) => isWord(el, 'pict') ? vml(el, paired) : isWord(el, 'drawing') ? drawingML(el) : undefined;
  const result = own(node);
  if (!result || someNode(paired ? alternate : node, n => carriesContent(n) || on(attr(n, 'hidden'))
    || n.local === 'effectLst' && n.children.length > 0
    || ['effectDag', 'blip', 'imagedata', 'textbox', 'object', 'OLEObject'].includes(n.local))) return;
  if (paired) for (const branch of alternate.children) {
    if (branch === node.parent) { if (branch.children.length !== 1) return; continue; }
    const other = branch.children.length === 1 && own(branch.children[0]!);
    if (!other || other.label !== result.label || Math.abs(other.width - result.width) > .051
      || Math.abs(other.height - result.height) > .051) return;
  }
  const frame = node.children[0]!;
  const match = /^arrow ([→←↔])$/u.exec(result.label);
  if (match && frame.local === 'anchor' && !on(get(frame, 'simplePos')) && result.height <= result.width * .01) {
    const offset = (key: string, base: string) => {
      const position = child(frame, frame.ns, key);
      if (get(position, 'relativeFrom') !== base || position?.children.length !== 1) return;
      return xmlInteger(child(position, frame.ns, 'posOffset')?.text.trim());
    };
    const x = offset('positionH', 'column'), y = offset('positionV', 'paragraph');
    if (x !== undefined && y !== undefined) return { label: result.label,
      arrow: { symbol: match[1]!, x: x / EMU_PER_TWIP, y: y / EMU_PER_TWIP, length: result.width * 20 } };
  }
  return { label: result.label };
}

// VML WordArt and Word text watermarks store visible text in <v:textpath string="..."/>
// on a shape instance, optionally preceded by <v:shapetype> template declarations.
export function vmlWordArt(node: XmlNode): { text: string; watermark: boolean; alt?: string } | undefined {
  if (!isWord(node, 'pict')) return;
  const shapes = node.children.filter(child => !(child.ns === VML_NAMESPACE && child.local === 'shapetype'));
  if (shapes.length !== 1) return;
  const shape = shapes[0]!;
  if (shape.ns !== VML_NAMESPACE || shape.local !== 'shape') return;
  if (someNode(shape, child => ['blip', 'imagedata', 'textbox', 'txbxContent', 'object', 'OLEObject', 'hlinkClick', 'hlinkHover'].includes(child.local)
    || Boolean(attr(child, 'href')?.trim()))) return;
  const style = vmlStyle(shape);
  if (style.get('visibility') === 'hidden' || style.get('display') === 'none') return;
  const textpaths = shape.children.filter(child => child.ns === VML_NAMESPACE && child.local === 'textpath');
  if (textpaths.length !== 1) return;
  const raw = attr(textpaths[0]!, 'string');
  if (!raw) return;
  const text = raw.replace(/\r\n?|\n/gu, ' ').replace(/\s+/gu, ' ').trim();
  if (!text) return;
  const id = attr(shape, 'id') ?? '';
  const alt = attr(shape, 'alt')?.replace(/\s+/gu, ' ').trim();
  const zIndex = Number(style.get('z-index'));
  const watermark = /watermark/iu.test(id) || (Number.isSafeInteger(zIndex) && zIndex < 0 && shape.children.some(child =>
    child.ns === VML_NAMESPACE && child.local === 'fill' && attr(child, 'opacity') !== undefined));
  return { text, watermark, ...(alt && alt !== text && { alt }) };
}

// A floating arrow has no inline character position. Use an actual
// horizontal blank between terms, never the nearest pair of labels.
export function placeParagraphArrow(parts: Segment[], paragraphId: string) {
  const drawings = parts.filter(p => p.shapeCaption);
  const drawing = drawings[0], arrow = drawing?.arrow;
  if (drawings.length !== 1 || !arrow || !drawing || drawing.anchoredTo !== paragraphId
    || arrow.x <= 0 || arrow.y < 0 || arrow.y > 800 || arrow.length < 200 || arrow.length > 4000) return;
  let candidate: { part: Segment; offset: number; size: number; gap: number } | undefined;
  let text = '';
  for (const part of parts) {
    if (part.anchoredTo) continue;
    if (part.tableBlock || part.resourceLink || part.externalHref || part.inlineMarker || part.text.includes('\n')) return;
    if (part.math) break;
    if (!part.generated && !part.script) {
      for (const match of part.text.matchAll(/(?<=[a-zA-Z\d)）]) {4,}(?=[a-zA-Z\d])/gu)) {
        if (candidate) return;
        candidate = { part, offset: match.index!, gap: text.length + match.index!, size: match[0].length };
      }
    }
    text += part.text;
    if (text.length > 256) return;
  }
  if (!candidate || text.includes(arrow.symbol)) return;
  const { part, offset, size, gap } = candidate;
  if (gap <= 0 || arrow.length / size < 35 || arrow.length / size > 210 || arrow.x / gap < 30 || arrow.x / gap > 300) return;
  const term = /[A-Za-z\d][(（][A-Za-z\d,+−-]{1,12}[)）]/u;
  if (!term.test(text.slice(0, gap)) || !term.test(text.slice(gap + size))) return;
  parts.splice(parts.indexOf(drawing), 1);
  parts.splice(parts.indexOf(part), 1, { ...part, text: part.text.slice(0, offset) },
    { text: ' ' + arrow.symbol + ' ', ids: drawing.ids, generated: true },
    { ...part, text: part.text.slice(offset + size) });
}

export function groupSimpleShapes(parts: Segment[], block: boolean) {
  const output: Segment[] = [];
  for (let i = 0; i < parts.length;) {
    const first = parts[i++]!;
    if (!first.shapeCaption) { output.push(first); continue; }
    const labels = [first.shapeCaption], ids = first.ids.slice();
    while (i < parts.length && parts[i]!.shapeCaption && parts[i]!.floatingShape === first.floatingShape) {
      const next = parts[i++]!;
      labels.push(next.shapeCaption!);
      ids.push(...next.ids);
    }
    const floating = block && first.floatingShape;
    if (floating && output.length && !output.at(-1)!.text.endsWith('\n')) output.push({ text: '\n', generated: true, ids });
    const title = labels.length > 1 ? 'shapes · ' + counted(labels).join(' · ') : first.shapeCaption;
    output.push({ ...first, text: '[' + (floating ? 'floating ' : '') + title + ']', ids, shapeCaption: labels.length > 1 ? undefined : first.shapeCaption });
    if (floating && parts[i]?.text.trim() && !parts[i]!.text.startsWith('\n')) output.push({ text: '\n', generated: true, ids });
  }
  parts.length = 0;
  for (const part of output) parts.push(part);
}
