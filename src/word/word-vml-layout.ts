import { mapOfficeArtBounds, type OfficeArtTransform } from '../office/binary-art.js';
import type { OfficeBox } from '../office/office-reading-order.js';
import type { DocDiagram, DocPrimitive } from '../doc/doc-drawing-geometry.js';
import { child, get } from '../pptx/pptx-xml.js';
import { VML_NAMESPACE as V, type BuildObject } from './word-graph-builder.js';
import { coordinate, pair, points, vmlLine, vmlOff, vmlReflections, vmlShapeType, vmlStyle, VML_SHAPES } from './word-vml.js';
import { vmlPath } from './word-vml-path.js';
import type { XmlNode } from './word-xml.js';

export interface VmlLayout extends DocDiagram { partial?: true }

function transform(node: XmlNode, outer: OfficeBox): OfficeArtTransform | undefined {
  const origin = pair(get(node, 'coordorigin') ?? '0,0'), size = pair(get(node, 'coordsize'));
  if (!origin || !size || size[0] <= 0 || size[1] <= 0) return;
  return { outer, group: [origin[0], origin[1], origin[0] + size[0], origin[1] + size[1]] };
}

function localFrame(style: ReadonlyMap<string, string>, root: boolean): OfficeBox | undefined {
  const left = root ? 0 : coordinate(style.get('left') ?? '0');
  const top = root ? 0 : coordinate(style.get('top') ?? '0');
  const size = (key: string) => root ? (points(style.get(key)) ?? 0) * 20 : coordinate(style.get(key));
  const width = size('width'), height = size('height');
  const flip = vmlReflections(style);
  if (left === undefined || top === undefined || !width || width < 0 || !height || height < 0 || !flip) return;
  return [left + (flip.x ? width : 0), top + (flip.y ? height : 0), left + (flip.x ? 0 : width), top + (flip.y ? 0 : height)];
}

function color(value?: string) {
  const raw = value?.split(' ')[0];
  if (raw === 'black' || raw === 'windowText') return 0;
  if (raw === 'white') return 0xffffff;
  return raw && /^#[\da-f]{6}$/iu.test(raw) ? parseInt(raw.slice(1), 16) : undefined;
}

function basic(node: XmlNode, style: Map<string, string>, id: number, bounds: OfficeBox, budget: { remaining: number },
  transpose: boolean): DocPrimitive | undefined {
  const type = vmlShapeType(node);
  const stroke = child(node, V, 'stroke'), fill = child(node, V, 'fill');
  const outlined = !vmlOff(get(stroke, 'on')) && !vmlOff(get(node, 'stroked')) && get(stroke, 'opacity') === undefined;
  const filled = !vmlOff(get(fill, 'on')) && !vmlOff(get(node, 'filled')) && get(fill, 'opacity') === undefined;
  const ink = color(get(stroke, 'color') ?? get(node, 'strokecolor'));
  const width = points(get(stroke, 'weight') ?? get(node, 'strokeweight') ?? '.75pt');
  const line = outlined && width && width > 0 ? { color: ink ?? 0, width: width * 20,
    dash: (get(stroke, 'dashstyle') ?? 'solid') === 'solid' ? 0 : 1 } : undefined;
  const paint = filled ? color(get(fill, 'color') ?? get(node, 'fillcolor')) ?? 0xffffff : undefined;
  if (!line && paint === undefined || style.has('opacity') || get(stroke, 'startarrow') || get(stroke, 'endarrow')) return;
  const raw = get(node, 'path');
  if (raw) {
    if (!line || filled || (budget.remaining -= raw.length) < 0) return;
    const box = transform(node, bounds), path = box && vmlPath(raw, box, transpose);
    if (path) return { id, bounds, kind: 'path', path, line };
    return;
  }
  const kind = node.local === 'oval' || type === '3' ? 'ellipse' : node.local === 'rect' || type === '1' ? 'rect' : undefined;
  if (kind) return { id, bounds, kind, line, fill: paint };
}

function quarterTurn(style: ReadonlyMap<string, string>, direction: number): OfficeBox | undefined {
  const box = localFrame(new Map(style).set('rotation', '0'), false);
  if (!box) return;
  const [l, t, r, b] = box, x = (l + r) / 2, y = (t + b) / 2;
  const w = (r - l) * direction / 2, h = (b - t) * direction / 2;
  return [x + h, y - w, x - h, y + w];
}

function lineItem(node: XmlNode, style: Map<string, string>, id: number, parent: OfficeArtTransform) {
  const stroke = vmlLine(node, false);
  if (!stroke) return;
  const x = coordinate(style.get('left') ?? '0'), y = coordinate(style.get('top') ?? '0');
  if (x === undefined || y === undefined || node.local === 'line' && (x || y)) return;
  const [l, t, r, b] = stroke.bounds;
  const bounds = mapOfficeArtBounds([l + x, t + y, r + x, b + y], parent);
  if (!bounds) return;
  const { width, start, end, dashed } = stroke;
  return { id, kind: 'line' as const, bounds, line: { color: color(stroke.color) ?? 0, width, start, end, dash: dashed ? 1 : 0 } };
}

// Store measurements in the same directed local twips as binary drawings.
// Owner identity comes from the actual XML occurrence. Office shape names
// and numeric spids are frequently duplicated across these nested groups.
export function vmlLayout(root: XmlNode, drawing: BuildObject, children: ReadonlyMap<XmlNode, BuildObject>): VmlLayout | undefined {
  const [group, extra] = root.children;
  if (!group || extra || group.ns !== V || group.local !== 'group') return;
  const outer = localFrame(vmlStyle(group), true), frame = outer && transform(group, outer);
  if (!frame || !outer) return;
  const width = Math.abs(outer[2] - outer[0]), height = Math.abs(outer[3] - outer[1]);
  const owned = new Map<XmlNode, BuildObject | null>();
  for (const [element, object] of children) {
    let owner = element.parent;
    while (owner && owner !== group && !(owner.ns === V && VML_SHAPES.has(owner.local))) owner = owner.parent;
    if (owner && owner !== group) owned.set(owner, owned.has(owner) ? null : object);
  }
  const placements = new Map<BuildObject, number>(), items: DocPrimitive[] = [];
  const budget = { remaining: 256 * 1024 };
  let count = 0, partial = false;
  function visit(parent: XmlNode, space: OfficeArtTransform, depth: number) {
    for (const node of parent.children) {
      if (node.ns !== V || node.local === 'shapetype') continue;
      if (++count > 1024 || depth >= 64) { partial = true; return; }
      const style = vmlStyle(node);
      if (style.get('visibility') === 'hidden' || style.get('display') === 'none') continue;
      const owner = owned.get(node);
      let item: DocPrimitive | undefined;
      if (!owner && (node.local === 'line' || vmlShapeType(node) === '32' && !get(node, 'path'))) {
        item = lineItem(node, style, count, space);
      } else {
        const rotation = Number(style.get('rotation') ?? 0);
        const turn = (owner?.kind === 'picture' || !owner && get(node, 'path')) && !style.has('flip') && Math.abs(rotation) % 180 === 90;
        const source = turn ? quarterTurn(style, (rotation % 360 + 360) % 360 === 90 ? 1 : -1) : localFrame(style, false);
        const bounds = source && mapOfficeArtBounds(source, space);
        if (bounds && node.local === 'group') {
          const inner = transform(node, bounds);
          if (inner) { visit(node, inner, depth + 1); continue; }
        } else if (bounds && owner && !owner.attributes.excludedFromDefault) {
          const picture = owner.kind === 'picture' && owner.route;
          item = { id: count, bounds, kind: picture ? 'image' : 'textbox', ...(picture && { picture }) };
        } else if (bounds && owner === undefined) item = basic(node, style, count, bounds, budget, !!turn);
      }
      if (!item || item.bounds.some(n => Math.abs(n) > 1e8)) { partial = true; continue; }
      items.push(item);
      if (owner) placements.set(owner, count);
    }
  }
  visit(group, frame, 0);
  if (count > 1024 || !items.length || items.length < 2 && !placements.size) return;
  for (const [object, id] of placements) {
    object.attributes.canvasId = id;
    if (object.kind === 'picture') object.attributes.diagramOwner = drawing.sourceId;
  }
  return { width, height, items, partial: partial || placements.size !== children.size || undefined };
}
