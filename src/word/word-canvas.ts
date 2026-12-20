import type { DocPrimitive } from '../doc/doc-drawing-geometry.js';
import { lineEndIndex, mapOfficeArtBounds, type OfficeArtTransform } from '../office/binary-art.js';
import { dimensions, frame } from '../office/drawingml-frame.js';
import type { OfficeBox } from '../office/office-reading-order.js';
import { readConnector, type ShapeConnector, type ShapeNode } from '../office/shape-graph.js';
import { A, child, get, isXml, xmlInteger } from '../pptx/pptx-xml.js';
import type { VectorLayout } from './word-types.js';
import { WORD_CANVAS } from './word-graph-builder.js';
import type { XmlNode } from './word-xml.js';

export const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const EMU_PER_TWIP = 635;

export function wordShapeId(node: XmlNode) {
  return xmlInteger(get(child(node, node.ns, 'cNvPr'), 'id'));
}

// Work in canvas EMUs until the last conversion to the common schematic
// coordinates. Reflections change the direction of a connector.
function directed(node: XmlNode | undefined, parent?: OfficeArtTransform): OfficeBox | undefined {
  if (!node || ['flipH', 'flipV'].some(k => !/^(?:0|1|true|false)$/u.test(get(node, k) ?? '0'))) return;
  const own = frame(node);
  if (!own || own[4]) return;
  const [x, y, w, h, , hFlip, vFlip] = own;
  const box: OfficeBox = [hFlip ? x + w : x, vFlip ? y + h : y, hFlip ? x : x + w, vFlip ? y : y + h];
  const bounds = parent ? mapOfficeArtBounds(box, parent) : box;
  if (bounds?.every(n => Number.isFinite(n) && Math.abs(n) <= 1e8 * EMU_PER_TWIP)) return bounds;
}

function groupSpace(group: XmlNode, parent?: OfficeArtTransform): OfficeArtTransform | undefined {
  const xfrm = child(child(group, WPG, 'grpSpPr'), A, 'xfrm');
  const outer = directed(xfrm, parent);
  const inner = dimensions(child(xfrm, A, 'chOff'), child(xfrm, A, 'chExt'));
  if (!outer || !inner || !inner[2] || !inner[3]) return;
  return { outer, group: [inner[0], inner[1], inner[0] + inner[2], inner[1] + inner[3]] };
}

function paint(node: XmlNode | undefined) {
  if (child(node, A, 'noFill')) return null;
  const solid = child(node, A, 'solidFill'), rgb = child(solid, A, 'srgbClr');
  const value = get(rgb, 'val');
  if (value && /^[0-9a-f]{6}$/iu.test(value) && !rgb?.children.length && solid?.children.length === 1) return parseInt(value, 16);
}

function primitive(id: number, properties: XmlNode, geometry: string | undefined, box: OfficeBox,
  label: boolean): DocPrimitive | null | undefined {
  const kind = geometry === 'straightConnector1' ? 'line' : geometry;
  if (kind !== 'rect' && kind !== 'ellipse' && kind !== 'line') return;
  const [l, t, r, b] = box;
  if (kind === 'line' ? l === r && t === b : l === r || t === b) return;
  const bounds: OfficeBox = [l / EMU_PER_TWIP, t / EMU_PER_TWIP, r / EMU_PER_TWIP, b / EMU_PER_TWIP];
  const pen = child(properties, A, 'ln'), fill = kind === 'line' ? null : paint(properties), ink = paint(pen);
  if (fill === undefined || ink === undefined) return;
  if (ink === null && fill === null) return label ? { id, kind: 'textbox', bounds } : null;
  if (ink === null) return { id, kind, bounds, fill: fill! };
  const width = xmlInteger(get(pen, 'w') ?? '9525');
  const start = lineEndIndex(get(child(pen, A, 'headEnd'), 'type')), end = lineEndIndex(get(child(pen, A, 'tailEnd'), 'type'));
  if (!width || width < 0 || start < 0 || end < 0 || kind !== 'line' && (start || end)) return;
  const dash = (get(child(pen, A, 'prstDash'), 'val') ?? 'solid') === 'solid' && !child(pen, A, 'custDash') ? 0 : 1;
  return { id, kind, bounds, line: { color: ink, width: width / EMU_PER_TWIP, start, end, dash }, fill: fill ?? undefined };
}

function canvasSize(node: XmlNode) {
  const data = node.parent, owner = data?.parent?.parent;
  if (!owner || data?.children.length !== 1 || !['inline', 'anchor'].includes(owner.local)) return;
  const extent = child(owner, owner.ns, 'extent');
  const w = xmlInteger(get(extent, 'cx')), h = xmlInteger(get(extent, 'cy'));
  if (w && h && w > 0 && h > 0 && Math.max(w, h) <= 1e8 * EMU_PER_TWIP) {
    return { width: w / EMU_PER_TWIP, height: h / EMU_PER_TWIP };
  }
}

// Use just the selected XML branch. A cNvCnPr can be a free stroke in a
// sketch. Endpoint claims, even malformed ones, stay in the relation view.
export function wordCanvas(elements: readonly XmlNode[]) {
  const root = elements.find(node => isXml(node, WORD_CANVAS, 'wpc'));
  const size = root && canvasSize(root);
  const groups = new Map<XmlNode, OfficeArtTransform>();
  const nodes: ShapeNode[] = [], connectors: ShapeConnector[] = [], items: DocPrimitive[] = [];
  const ids = new Set<number>();
  let complete = !!size;
  for (const node of elements) {
    if (['stCxn', 'endCxn', 'linkedTxbx', 'object', 'OLEObject', 'blip', 'pic', 'contentPart', 'graphicFrame', 'custGeom',
      'effectDag', 'scene3d', 'sp3d', 'hlinkClick', 'hlinkHover', 'AlternateContent'].includes(node.local)
      || node.local === 'effectLst' && node.children.length) complete = false;
    const parent = node.parent;
    if (node.ns === WPG && (node.local === 'wgp' || node.local === 'grpSp')) {
      const space = parent && (parent === root || groups.has(parent)) && groupSpace(node, groups.get(parent));
      if (space) groups.set(node, space);
      continue;
    }
    if (node.local !== 'wsp' || node.ns !== WPS && !isXml(node, A, 'wsp')) continue;
    const rawId = wordShapeId(node);
    const id = rawId && rawId > 0 ? rawId : -(nodes.length + connectors.length + 1);
    const sourceObject = id > 0 ? 'shape-' + id : 'anonymous-' + -id;
    const properties = child(node, node.ns, 'spPr'), binding = child(node, node.ns, 'cNvCnPr');
    const geometry = get(child(properties, A, 'prstGeom'), 'prst');
    const group = parent?.ns === WPG ? wordShapeId(parent) : undefined;
    const bounds = parent && (parent.ns !== WPG || groups.has(parent)) && directed(child(properties, A, 'xfrm'), groups.get(parent));
    if (binding) {
      const straight = geometry === 'line' || geometry === 'straightConnector1';
      connectors.push({ ...readConnector(sourceObject, binding, properties), group, ...(bounds && straight && { segment: bounds }) });
    } else {
      const box: OfficeBox | undefined = bounds && bounds[0] !== bounds[2] && bounds[1] !== bounds[3]
        ? [Math.min(bounds[0], bounds[2]), Math.min(bounds[1], bounds[3]), Math.max(bounds[0], bounds[2]), Math.max(bounds[1], bounds[3])] : undefined;
      nodes.push({ id, sourceObject, group, geometry, ...(box && { box }) });
    }
    if (!complete) continue;
    if (!bounds || !properties || !parent || parent !== root && !groups.has(parent) || ids.has(id) || ids.size >= 1024
      || id < 0 && child(node, node.ns, 'txbx')) { complete = false; continue; }
    ids.add(id);
    const item = primitive(id, properties, geometry, bounds, !!child(node, node.ns, 'txbx'));
    if (item === undefined) complete = false;
    else if (item) items.push(item);
  }
  const layout: VectorLayout | undefined = complete && size && items.length >= 2 ? { ...size, items } : undefined;
  const canvas = !layout && connectors.length ? { nodes, connectors } : undefined;
  return { canvas, layout };
}
