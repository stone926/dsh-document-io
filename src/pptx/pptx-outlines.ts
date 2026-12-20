import type { SlideOutline } from './pptx-layout-types.js';
import { relativePosition } from '../office/office-reading-order.js';
import type { XmlNode } from '../word/word-xml.js';
import type { PptxBox, PptxItem, PptxPage, PptxShapeNode, PptxStructure, PptxTable } from './pptx-types.js';
import { A, P, child, get, isXml } from './pptx-xml.js';
import { tableMarks } from './pptx-table-marks.js';

export function placedId(item: PptxItem) {
  const source = 'placedShape' in item && item.placedShape || item.sourceObject;
  const match = /[#/]shape-(\d+)(?:\/|$)/u.exec(source ?? '');
  return match ? Number(match[1]) : undefined;
}

const width = (box: PptxBox) => box[2] - box[0];
const height = (box: PptxBox) => box[3] - box[1];
const area = (box: PptxBox) => width(box) * height(box);

export function addOutline(page: PptxPage, id: number, box: PptxBox, geometry: string, stroke: string, border: string,
  pictureFrame = false) {
  if (id <= 0 || !page.size || box[0] < 0 || box[1] < 0 || box[2] > page.size.width || box[3] > page.size.height
    || width(box) <= 0 || height(box) <= 0 || area(box) > page.size.width * page.size.height * .65
    || ['black', 'white', 'gray'].includes(stroke) || !['ellipse', 'rect', 'roundRect'].includes(geometry)
    || (page.outlines?.length ?? 0) >= 64) return;
  const name = border + (geometry === 'ellipse' ? ' oval' : ' box');
  (page.outlines ??= []).push({ id, box, geometry, name, ...(pictureFrame && { pictureFrame: true }) });
}

export function shortStroke(page: PptxPage, id: number, box: PptxBox) {
  const w = width(box), h = height(box), unit = 12700;
  if (!page.size || id <= 0 || ![w, h].every(n => n >= 3 * unit && n <= 36 * unit)
      || w > 2 * h || w < h * .25 || (page.outlines?.length ?? 0) >= 64) return;
  (page.outlines ??= []).push({ id, box, geometry: 'line', name: 'diagonal stroke' });
}

export function collectOutline(page: PptxPage, node: PptxShapeNode, properties: XmlNode, paint?: { stroke?: string; border?: string }) {
  const { box, transform } = node, geometry = get(child(properties, A, 'prstGeom'), 'prst');
  if (!box || !transform || transform.matrix[1] || transform.matrix[2] || !geometry || !paint?.border || !paint.stroke
    || get(child(properties, A, 'ln'), 'w') === '0' || child(properties, A, 'custGeom')) return;
  addOutline(page, node.shapeId, box, geometry, paint.stroke, paint.border, isXml(node.element, P, 'pic'));
}

function inside(a: PptxBox, b: PptxBox, text = false) {
  const margin = Math.min((text ? 12 : 6) * 12700, width(a) * .1, height(a) * .1);
  return a[0] >= b[0] - margin && a[2] <= b[2] + margin && a[1] >= b[1] - margin && a[3] <= b[3] + margin;
}

function position(a: PptxBox, b: PptxBox) {
  return relativePosition([a[0] - b[0], a[1] - b[1], a[2] - b[0], a[3] - b[1]], { width: width(b), height: height(b) });
}

interface Target { id: number; box: PptxBox; order: number; table?: PptxTable; figure?: number; text?: true; symbols?: true }

// The slide order and the source placement are both required. Multiple
// possible owners, clipped items and collisions of object IDs stay separate.
export function placeOutlines(page: PptxPage, structure: PptxStructure) {
  if (!page.outlines?.length || !page.inventory) return;
  const shapes = page.inventory.shapes;
  if (shapes.length > 2048) return;
  const visible = new Map<number, Target | undefined>();
  for (const { id, order, hidden, viewport, bounds } of shapes) {
    visible.set(id, id > 0 && !visible.has(id) && !hidden && bounds && viewport === 'inside' && area(bounds) > 0
      ? { id, box: bounds, order } : undefined);
  }
  for (const item of structure.tables) {
    const target = visible.get(placedId(item) ?? 0);
    if (!target || !item.geometryTrusted || item.reconstruction && item.reconstruction.method !== 'shape-grid') continue;
    const saved = item.prov[0]?.bbox;
    if (!saved || saved.coord_origin !== 'TOPLEFT' || item.prov.length !== 1) continue;
    if (item.reconstruction) {
      const box: PptxBox = [saved.l, saved.t, saved.r, saved.b];
      if (!inside(box, target.box) || !inside(target.box, box)) continue;
      target.box = box;
    }
    target.table = item;
  }
  for (const item of structure.pictures) {
    const target = visible.get(placedId(item) ?? 0);
    if (target && item.content_layer === 'body' && !item.equationPreview && !item.ink && !item.inkLayer && !item.modelPreview) {
      target.figure = item.sourceOrdinal;
    }
  }
  for (const item of structure.texts) {
    const target = visible.get(placedId(item) ?? 0);
    if (target && !item.generated && item.content_layer === 'body' && !item.partlyOccluded && !item.occluded && item.text.trim()) {
      target.text = true;
      if (/[⊂⊆⊇⊃∈∋=≈≡≤≥→←⇔⇒]/u.test(item.text)) target.symbols = true;
    }
  }
  const content = [...visible.values()].filter((t): t is Target => !!(t?.figure || t?.table || t?.text));
  const tables = new Map<PptxTable, PptxBox>();
  for (const shape of page.outlines) {
    const source = visible.get(shape.id);
    if (shape.pictureFrame) {
      if (source && !source.table && (source.text || source.figure)) shape.around = [source.id];
      continue;
    }
    if (!source || source.text || source.figure || source.table) continue;
    const targets = content.filter(t => t.order < source.order);
    const matches = targets.filter(t => inside(shape.box, t.box, t.text) && area(shape.box) < .9 * area(t.box));
    // A large text placeholder behind a separate table or screenshot
    // often spans most of the slide, including empty space below the text.
    const foreground = matches.filter(t => t.figure || t.table);
    const over = foreground.length === 1 && matches.every(t => t.order <= foreground[0]!.order) ? foreground : matches;
    const around = targets.filter(t => inside(t.box, shape.box));
    if (shape.geometry === 'line' && (over.length !== 1 || !over[0]!.symbols || foreground.length || around.length
      || !inside(shape.box, over[0]!.box))) continue;
    if (over.length === 1 && (!around.length || over[0]!.text && around.every(t => t.text))) {
      const target = over[0]!, where = position(shape.box, target.box);
      if (!where) continue;
      if (target.table) {
        if (target.table.overlappingTables?.length || (target.table.visualOverlays?.length ?? 0) >= 64) continue;
        (target.table.visualOverlays ??= []).push({ geometry: shape.geometry, sourceObject: page.sourcePart + '#shape-' + shape.id,
          bounds: shape.box, outline: { name: shape.name, position: where } });
        tables.set(target.table, target.box);
      } else shape.over = { id: target.id, position: where, figure: target.figure };
    } else if (!over.length && around.length && around.length <= 6 && around.every(t => !t.table)
      && shape.geometry !== 'ellipse' && around.reduce((a, t) => a + area(t.box), 0) > area(shape.box) * .27) {
      shape.around = around.map(t => t.id);
    }
  }
  for (const [table, box] of tables) tableMarks(table, box, table.visualOverlays!);
  if (!page.shapeGraph) return;
  const byId = new Map(page.outlines.map(s => [s.id, s]));
  for (const node of page.shapeGraph.nodes) {
    const mark = byId.get(node.id), target = mark?.over;
    if (!mark || !target?.figure || node.text || node.hidden) continue;
    const base = visible.get(target.id)!;
    const x = Math.round((mark.box[0] + mark.box[2] - 2 * base.box[0]) * 50 / width(base.box));
    const y = Math.round((mark.box[1] + mark.box[3] - 2 * base.box[1]) * 50 / height(base.box));
    const duplicate = page.outlines.some(m => m !== mark && m.name === mark.name && m.over?.id === target.id
      && m.over.position === target.position);
    const position = duplicate ? 'x' + x + '%, y' + y + '%' : target.position;
    node.overlay = 'figure ' + target.figure + ' · ' + mark.name + ' (' + position + ')';
  }
}
