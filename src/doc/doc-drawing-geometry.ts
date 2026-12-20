import { lineDescription } from '../office/shape-connections.js';
import { binaryLineEnd, binaryPicture, drawingFlag, mapOfficeArtBounds, type ArtProperties, type OfficeArtTransform } from '../office/binary-art.js';
import { drawingPath, type DrawingCommand } from './doc-drawing-path.js';
import type { OfficeBox } from '../office/office-reading-order.js';

export const MAX_DIAGRAM_SHAPES = 1024;

export interface GeometryShape {
  id: number; type: number; flags: number; group?: number; hidden: boolean; props: ArtProperties;
  bounds?: OfficeBox; frame?: OfficeBox;
  picture?: string; textBox?: string;
}

export interface DocPrimitive {
  id: number;
  kind: 'line' | 'rect' | 'ellipse' | 'image' | 'textbox' | 'path';
  path?: DrawingCommand[];
  bounds: OfficeBox;
  line?: { color: number; width: number; dash?: number; start?: number; end?: number };
  fill?: number;
  picture?: string;
  textBox?: string;
  textInsets?: OfficeBox;
}

export interface DocDiagram {
  width: number;
  height: number;
  items: DocPrimitive[];
}

const kinds = new Map<number, DocPrimitive['kind']>([
  [0, 'path'], [1, 'rect'], [3, 'ellipse'], [20, 'line'], [32, 'line'], [75, 'image'], [202, 'textbox'],
]);

function reflect([x, y, right, bottom]: OfficeBox, flags: number): OfficeBox {
  const h = flags & 0x40, v = flags & 0x80;
  return [h ? right : x, v ? bottom : y, h ? x : right, v ? y : bottom];
}

function primitive(shape: GeometryShape, bounds: OfficeBox): DocPrimitive | undefined {
  const { id, props: { values }, picture, textBox } = shape;
  const kind = kinds.get(shape.type);
  if (!kind || kind !== 'line' && (bounds[0] === bounds[2] || bounds[1] === bounds[3])) return;
  if (!picture && (kind === 'image' || binaryPicture(shape.props))) return;
  const path = kind === 'path' ? drawingPath(shape.props, bounds) : undefined;
  if (kind === 'path' ? !path : shape.props.segments || shape.props.vertices) return;
  const edges = kind !== 'image' && kind !== 'textbox';
  const stroke = drawingFlag(values.get(0x1ff) ?? 0, 8, edges) && (values.get(0x1c1) ?? 65536) !== 0;
  const fill = kind !== 'line' && kind !== 'image' && drawingFlag(values.get(0x1bf) ?? 0, 16, edges)
    && (values.get(0x182) ?? 65536) !== 0;
  const start = values.get(0x1d0) ?? 0, end = values.get(0x1d1) ?? 0;
  const size = values.get(0x1cb) ?? 9525;
  if (start > 5 || end > 5 || (start || end) && kind !== 'line' || size > 0x132f540) return;
  if (fill && values.get(0x180) || values.get(0x1cd) || values.has(0x145) || values.has(0x146)) return;
  // OfficeArtCOLORREF has RGB in its low three bytes. Scheme references
  // use neutral colors in the schematic, never the palette index as RGB.
  const color = (code: number | undefined, neutral: number) => code !== undefined && code <= 0xffffff ? code : neutral;
  let textInsets: OfficeBox | undefined;
  if (textBox && !picture) {
    const margins = [0x81, 0x82, 0x83, 0x84].map((key, i) => (values.get(key) ?? (i % 2 ? 45720 : 91440)) / 635);
    if (margins.some(n => n > 0x132f540 / 635)) return;
    textInsets = [margins[0]!, margins[1]!, margins[2]!, margins[3]!];
  }
  return { id, kind, bounds, ...(path && { path }), ...(textInsets && { textInsets }),
    ...(stroke && { line: { color: color(values.get(0x1c0), 0), width: size / 635, dash: values.get(0x1ce),
      ...(start && { start }), ...(end && { end }) } }),
    ...(fill && { fill: color(values.get(0x181), 0xffffff) }),
    ...(picture && { picture }), ...(textBox && { textBox }) };
}

// Unlike a group, a single line may have a zero-width or zero-height
// anchor. Its ends are directed in the local, reflected coordinate system.
export function standaloneLine(bounds: number[], shape: GeometryShape) {
  const { flags, props } = shape;
  if (shape.hidden || shape.picture || shape.textBox || flags & 0x12f || props.invalidGeometry || props.values.get(4)
    || bounds.length !== 4 || shape.type !== 20 && shape.type !== 32) return;
  const w = bounds[2]! - bounds[0]!, h = bounds[3]! - bounds[1]!;
  if (w < 0 || h < 0 || !(w || h) || Math.max(w, h) > 1e6) return;
  const item = primitive(shape, reflect([0, 0, w, h], flags));
  if (!item?.line?.width) return;
  const { line } = item, head = binaryLineEnd(line.start), tail = binaryLineEnd(line.end);
  const { text, arrow } = lineDescription(item.bounds, head, tail);
  const gap = !line.dash && arrow && !text.includes('(') && h <= w * .01 ? arrow : undefined;
  return { text: (line.dash ? 'dashed ' : '') + text, gap };
}

// A diagram has one FSPA anchor. Its child rectangles are transformed into
// local twips, never into page coordinates. Reject the entire group when
// any visible member has no unambiguous geometry.
export function docDiagram(bounds: number[], shapes: GeometryShape[]): DocDiagram | undefined {
  const root = shapes[0];
  if (!root?.frame || root.hidden || !(root.flags & 1) || root.flags & 2 || shapes.length > MAX_DIAGRAM_SHAPES) return;
  const width = bounds[2]! - bounds[0]!, height = bounds[3]! - bounds[1]!;
  if (width <= 0 || height <= 0 || width > 1e6 || height > 1e6) return;
  return placedDiagram(width, height, shapes, new Map([[root.id, [0, 0, width, height]]]));
}

interface PictureAnchor { id: number; bounds: number[]; positioning: number }

// Word.Picture.8 uses a separate Spa for each top-level shape. Only
// combine complete frames with a common horizontal and vertical origin.
// The caller checks that paragraph-relative anchors have the same owner.
export function pictureDiagram(anchors: PictureAnchor[], shapes: GeometryShape[]) {
  if (!anchors.length || anchors.length > MAX_DIAGRAM_SHAPES || shapes.length > MAX_DIAGRAM_SHAPES) return;
  const placements = new Map<number, OfficeBox>();
  const origin = anchors[0]!.positioning & 0x1e;
  if ((origin & 6) === 6 || (origin & 24) === 24) return;
  let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity;
  for (const { id, bounds, positioning } of anchors) {
    if (!id || placements.has(id) || (positioning & 0x1e) !== origin
      || bounds.length !== 4 || !bounds.every(Number.isSafeInteger)) return;
    const x = bounds[0]!, y = bounds[1]!, x2 = bounds[2]!, y2 = bounds[3]!;
    if (x > x2 || y > y2 || x === x2 && y === y2) return;
    left = Math.min(x, left);
    top = Math.min(y, top);
    right = Math.max(x2, right);
    bottom = Math.max(y2, bottom);
    placements.set(id, [x, y, x2, y2]);
  }
  const width = right - left, height = bottom - top;
  if (width <= 0 || height <= 0 || width > 1e6 || height > 1e6) return;
  const roots = shapes.filter(shape => !(shape.flags & 2));
  if (roots.length !== anchors.length || roots.some(s => !placements.has(s.id) || s.hidden)) return;
  for (const [id, [x, y, x2, y2]] of placements) placements.set(id, [x - left, y - top, x2 - left, y2 - top]);
  return placedDiagram(width, height, shapes, placements);
}

function placedDiagram(width: number, height: number, shapes: GeometryShape[], roots: Map<number, OfficeBox>) {
  const groups = new Map<number, OfficeArtTransform>(), ids = new Set<number>();
  const items: DocPrimitive[] = [];
  let pictures = 0, segments = 0;
  for (const s of shapes) {
    if (!s.id || ids.has(s.id)) return;
    ids.add(s.id);
    if (s.hidden) continue;
    if (s.props.invalidGeometry || s.props.values.get(4) || s.flags & 0x2c) return;
    let rect = roots.get(s.id);
    if (!rect) {
      const parent = s.group && groups.get(s.group);
      if (!(s.flags & 2) || !parent || !s.bounds || s.bounds[0] > s.bounds[2] || s.bounds[1] > s.bounds[3]) return;
      rect = mapOfficeArtBounds(s.bounds, parent);
    }
    if (!rect || rect.some((n, i) => n < -1 || n > (i % 2 ? height : width) + 1)) return;
    const outer = reflect(rect, s.flags);
    if (s.flags & 1) {
      if (!s.frame || s.frame[0] >= s.frame[2] || s.frame[1] >= s.frame[3] || s.textBox || s.picture || outer[2] === outer[0] || outer[3] === outer[1]) return;
      groups.set(s.id, { group: s.frame, outer });
      continue;
    }
    const item = primitive(s, outer);
    if (!item) return;
    if (item.picture && ++pictures > 32) return;
    segments += item.path?.length ?? 0;
    if (segments > 8192) return;
    items.push(item);
  }
  if (items.length >= 2 && items.some(i => i.line || i.fill !== undefined || i.picture)) return { width, height, items };
}

export function diagramSize(diagram: DocDiagram, dpi?: number) {
  const edge = Math.max(diagram.width, diagram.height);
  const scale = dpi ? dpi / 1440 : 1024 / edge;
  const pad = edge / 40;
  return { width: Math.ceil((diagram.width + 2 * pad) * scale), height: Math.ceil((diagram.height + 2 * pad) * scale) };
}
