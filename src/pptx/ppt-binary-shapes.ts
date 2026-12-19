import { binaryArtProperties, type ArtProperties } from '../office/binary-art.js';
import { visibility, type SlideInventory } from '../office/object-coverage.js';
import { shapeGraph, type ShapeConnector } from '../office/shape-graph.js';
import { pptDrawingShapeEntries, pptSingletonRecord, pptSlideDrawing, pptSmallShapeAnchor } from './legacy-ppt-text.js';
import type { PptRecord } from './legacy-ppt.js';
import { toEmu, type BinaryDirectory } from './ppt-binary-directory.js';
import type { PptxBox, PptxPage } from './pptx-types.js';
import { tiled } from './pptx-shape-grid.js';
import { tableCell, tableRecord } from './pptx-tables.js';

export interface BinaryShape {
  id: number;
  record: PptRecord;
  flags: number;
  type: number;
  box: PptxBox | null;
  parent?: number;
  hidden: boolean;
  props: ArtProperties;
  picture?: number;
  source: string;
}

export function binaryShapes(directory: BinaryDirectory, slide: PptRecord, page: PptxPage) {
  const { stream, children } = directory;
  const shapes: BinaryShape[] = [], rules: Buffer[] = [];
  const drawing = pptSlideDrawing(slide, children);
  if (!drawing) return { shapes, rules };
  const inventory: SlideInventory = { shapes: [], relationships: [] };
  page.inventory = inventory;
  const groups = new Map<number, number>();
  for (const { shape: record, transform, groupOffset, parentGroupOffset } of pptDrawingShapeEntries(stream, drawing, children,
    () => directory.text.issues.add('drawing-depth-budget'))) {
    const fields = [...children(record)];
    const data = pptSingletonRecord(fields, 0xf00a);
    if (!data || data.end - data.body !== 8) continue;
    const fsp = stream.read(data.body, 8);
    const id = fsp.readUInt32LE(0), flags = fsp.readUInt32LE(4);
    if (flags & 8 || !id) continue;
    const props = binaryArtProperties(stream, fields);
    const bounds = pptSmallShapeAnchor(stream, record, children, flags, transform)?.bounds;
    const box: PptxBox | null = bounds ? [toEmu(bounds[0]), toEmu(bounds[1]), toEmu(bounds[2]), toEmu(bounds[3])] : null;
    const type = data.flags >>> 4;
    const picture = props.values.get(0x104) || props.values.get(0x186);
    const kind = flags & 1 ? 'grpSp' : flags & 16 ? 'ole' : picture ? 'pic' : flags & 256 ? 'cxnSp' : 'sp';
    const owner = flags & 1 ? parentGroupOffset : groupOffset;
    const order = shapes.length + 1, parent = owner === undefined ? undefined : groups.get(owner);
    if (flags & 1 && groupOffset !== undefined) groups.set(groupOffset, order);
    const bits = props.values.get(0x3bf) ?? 0;
    const hidden = (bits & 0x20002) === 0x20002 || !!(parent && shapes[parent - 1]?.hidden);
    shapes.push({ id, type, flags, box, hidden, parent, record, props, picture, source: page.sourcePart + '#shape-' + id });
    inventory.shapes.push({ order, id, kind, parent, viewport: visibility({ box }, page.size), ...(box && { bounds: box }),
      ...(hidden && { hidden: true }), ...(picture && { references: ['BStore/' + picture] }) });
  }
  for (const index of new Set(shapes.flatMap(s => s.picture ? [s.picture] : []))) {
    inventory.relationships.push({ id: 'BStore/' + index, kind: 'image', referenced: true,
      state: directory.figures.part(index) ? 'referenced' : 'missing-part', part: directory.figures.part(index) });
  }
  for (const r of children(drawing)) if (r.kind === 0xf005) for (const child of children(r)) {
    if (child.kind === 0xf012 && child.end - child.body === 24) rules.push(stream.read(child.body, 24));
  }
  return { shapes, rules };
}

const arrows = [undefined, 'triangle', 'stealth', 'diamond', 'oval', 'arrow'];
export function binaryConnections(shapes: BinaryShape[], rules: Buffer[], labels: Map<number, string>) {
  const connectors: ShapeConnector[] = [];
  const byId = new Map<number, BinaryShape | null>();
  for (const shape of shapes) byId.set(shape.id, byId.has(shape.id) ? null : shape);
  const ids = new Set<number>();
  for (const rule of rules) {
    const id = rule.readUInt32LE(12), edge = byId.get(id);
    if (!edge || edge.hidden) continue;
    ids.add(id);
    const end = (n: number) => {
      const key = rule.readUInt32LE(4 + n * 4), site = rule.readUInt32LE(16 + n * 4);
      return key && key !== 0xffffffff ? { id: key, ...(site !== 0xffffffff && { site }) } : undefined;
    };
    const a = end(0), b = end(1);
    if (!a && !b) continue;
    connectors.push({ sourceObject: edge.source, start: a, end: b,
      head: arrows[edge.props.values.get(0x1d0) ?? 0], tail: arrows[edge.props.values.get(0x1d1) ?? 0],
      ...(edge.props.values.get(0x1ce) && { dash: 'dashed' }), label: labels.get(id) });
  }
  if (!connectors.length) return;
  return shapeGraph(shapes.filter(s => !s.hidden && !ids.has(s.id) && !(s.flags & 1)).map(s => ({
    id: s.id, text: labels.get(s.id), sourceObject: s.source, group: s.parent ? shapes[s.parent - 1]?.id : undefined,
  })), connectors);
}

// A binary table is an OfficeArt group of cell shapes and borders. Require
// both the table flag and a non-overlapping grid in the group's coordinate space.
export function binaryTables(shapes: BinaryShape[], labels: Map<number, string>, number: number) {
  const groups = new Map<number, BinaryShape[]>();
  for (const [index, s] of shapes.entries()) {
    if (s.hidden) continue;
    if (s.flags & 1 && (s.props.values.get(0x39f) ?? 0) & 1) groups.set(index + 1, []);
    if (s.parent && s.box && (s.type === 1 || s.type === 202) && !s.picture) groups.get(s.parent)?.push(s);
  }
  const tables = [];
  for (const [index, cells] of groups) {
    if (cells.length < 3 || cells.length > 10000 || !cells.some(s => labels.has(s.id))) continue;
    const grid = tiled(cells.map(s => ({ text: labels.get(s.id) ?? '', shapeId: s.id })), cells.map(s => s.box!));
    if (!grid || grid.cells.reduce((n, c) => n + c.rowSpan * c.colSpan, 0) !== grid.rows * grid.columns) continue;
    const table = tableRecord(number, grid.box, grid.rows, grid.columns,
      grid.cells.map((c, n) => tableCell(c.row, c.column, c.text, c.rowSpan, c.colSpan,
        { sourceObject: cells[n]!.source, associationConfidence: 'shape-grid' })),
      shapes[index - 1]!.source + '/table', {
        columnWidths: grid.columnEdges.slice(1).map((edge, i) => edge - grid.columnEdges[i]!),
        rowHeights: grid.rowEdges.slice(1).map((edge, i) => edge - grid.rowEdges[i]!),
        geometryTrusted: true, reconstruction: { method: 'shape-grid', cells: cells.length },
      });
    tables.push({ table, cells, box: grid.box });
  }
  return tables;
}
