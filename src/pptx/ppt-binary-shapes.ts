import { colorWord } from '../font/font-theme.js';
import { addOutline, shortStroke } from './pptx-outlines.js';
import { drawingFlag, binaryArtProperties, binaryShapePreset, binaryPicture, drawingConnectors, type ArtProperties } from '../office/binary-art.js';
import { visibility, type SlideInventory } from '../office/object-coverage.js';
import { shapeParagraphs } from '../office/shape-labels.js';
import { shapeGraph } from '../office/shape-graph.js';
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
    const tableGroup = !!(flags & 1 && (props.values.get(0x39f) ?? 0) & 1);
    const bounds = tableGroup && !props.values.get(4) ? transform?.outer
      : pptSmallShapeAnchor(stream, record, children, flags, transform)?.bounds;
    const box: PptxBox | null = bounds ? [toEmu(bounds[0]), toEmu(bounds[1]), toEmu(bounds[2]), toEmu(bounds[3])] : null;
    const type = data.flags >>> 4;
    const picture = binaryPicture(props);
    const kind = tableGroup ? 'tableGroup' : flags & 1 ? 'grpSp' : flags & 16 ? 'ole' : picture ? 'pic' : flags & 256 ? 'cxnSp' : 'sp';
    const owner = flags & 1 ? parentGroupOffset : groupOffset;
    const order = shapes.length + 1, parent = owner === undefined ? undefined : groups.get(owner);
    if (flags & 1 && groupOffset !== undefined) groups.set(groupOffset, order);
    const bits = props.values.get(0x3bf) ?? 0;
    const hidden = (bits & 0x20002) === 0x20002 || !!(parent && shapes[parent - 1]?.hidden);
    const preset = binaryShapePreset(type);
    if (box && !hidden && !props.values.get(4) && preset && /^(?:left|right)(?:Brace|Bracket)$/u.test(preset)) {
      (page.layoutBraces ??= []).push({ shapeId: id, box, kind: preset.endsWith('Brace') ? 'brace' : 'bracket',
        openRight: preset.startsWith('left') !== Boolean(flags & 0x40),
        tip: (box[1] + box[3]) / 2 });
    }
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

export function binaryOutline(page: PptxPage, shape: BinaryShape) {
  const { id, box, props: { values } } = shape, preset = binaryShapePreset(shape.type);
  const pictureFrame = !!shape.picture && preset === 'pic';
  const ink = values.get(0x1c0);
  if (!box || !preset || shape.picture && !pictureFrame || shape.hidden || values.get(4)
    || !drawingFlag(values.get(0x1ff) ?? 0, 8, !pictureFrame)
    || (values.get(0x1c1) ?? 65536) !== 65536 || values.get(0x1cb) === 0 || values.get(0x1d0) || values.get(0x1d1)) return;
  if (preset === 'line' && !values.get(0x1ce)) return shortStroke(page, id, box);
  if (ink === undefined || ink > 0xffffff || !pictureFrame && drawingFlag(values.get(0x1bf) ?? 0, 16, true)) return;
  const color = colorWord(Buffer.from([ink, ink >> 8, ink >> 16]).toString('hex'));
  if (color) addOutline(page, id, box, pictureFrame ? 'rect' : preset, color,
    values.get(0x1ce) ? 'dashed ' + color : color, pictureFrame);
}

export function binaryConnections(shapes: BinaryShape[], rules: Buffer[], labels: Map<number, string>) {
  const { ids, connectors } = drawingConnectors(shapes, rules, labels);
  if (!connectors.length) return;
  return shapeGraph(shapes.filter(s => !s.hidden && !ids.has(s.id) && !(s.flags & 1)).map(s => ({
    id: s.id, text: shapeParagraphs(labels.get(s.id)?.split('\n') ?? []) || undefined, box: s.box ?? undefined, geometry: binaryShapePreset(s.type),
    sourceObject: s.source, group: s.parent && !(shapes[s.parent - 1]!.flags & 4) ? shapes[s.parent - 1]!.id : undefined,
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
