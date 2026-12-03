import { DocumentError } from './errors.js';
import { columnName, worksheetDrawingInRange } from './grid.js';
import type { Rectangle, WorksheetDrawingText, WorksheetObject } from './grid-types.js';
import { xlsxCorrupt, xlsxTooLarge, type WorkbookBudget } from './xlsx-budget.js';
import { readOfficeXml, relationshipKind, type XlsxRelationship } from './xlsx-opc.js';
import { attr, type XlsxXmlTag } from './xlsx-xml.js';
import type { XlsxZip } from './xlsx-zip.js';

const SHEET_DRAWING = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing',
]);
const DRAWINGML = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/main',
  'http://purl.oclc.org/ooxml/drawingml/main',
]);
const ANCHORS = new Map<string, WorksheetDrawingText['anchor']>([
  ['absoluteAnchor', 'absolute'], ['oneCellAnchor', 'one-cell'], ['twoCellAnchor', 'two-cell'],
]);
const ANCHOR_METADATA = new Set(['from', 'to', 'pos', 'ext', 'clientData']);
const GROUP_METADATA = new Set(['nvGrpSpPr', 'grpSpPr']);
const COORDINATE_LIMITS = { col: 16384, row: 1048576 };

type Coordinate = Partial<Record<'col' | 'row' | 'colOff' | 'rowOff', number>>;
interface Anchor {
  kind: WorksheetDrawingText['anchor'];
  from: Coordinate;
  to: Coordinate;
}
interface Shape {
  depth: number;
  record: WorksheetDrawingText;
  selected: boolean;
  hasText: boolean;
  textBox: boolean;
  paragraph?: { parts: string[]; chars: number };
  textDepth?: number;
  nodes: number;
  bytes: number;
}

function anchorRange(anchor: Anchor): string | undefined {
  const { from, to, kind } = anchor;
  if (!from.col || !from.row || kind === 'absolute') return;
  const address = `${columnName(from.col)}${from.row}`;
  if (kind === 'one-cell') return address;
  if (!to.col || !to.row || from.col > to.col || from.row > to.row) return;
  const lastCol = to.colOff === 0 && to.col > from.col ? to.col - 1 : to.col;
  const lastRow = to.rowOff === 0 && to.row > from.row ? to.row - 1 : to.row;
  return `${address}:${columnName(lastCol)}${lastRow}`;
}

async function readDrawing(archive: XlsxZip, part: string, range: Rectangle | undefined, budget: WorkbookBudget, signal?: AbortSignal) {
  const stack: XlsxXmlTag[] = [], textShapes: WorksheetDrawingText[] = [];
  const groups: { depth: number; hidden: boolean }[] = [];
  let namespace = '', anchor: Anchor | undefined, shape: Shape | undefined, interpreted = false, partial = false;
  let artifactBytes = 0;
  let coordinate: { target: Coordinate; axis: keyof Coordinate; text: string } | undefined;
  const isSheetDrawing = (tag: XlsxXmlTag | undefined, name: string) => tag?.uri === namespace && tag.local === name;
  const isDrawing = (tag: XlsxXmlTag | undefined, name: string) => !!tag && DRAWINGML.has(tag.uri) && tag.local === name;
  const enabled = (tag: XlsxXmlTag, name: string) => ['1', 'true'].includes(attr(tag, name) ?? '');
  const appendText = (value: string) => {
    const paragraph = shape!.paragraph!;
    paragraph.chars += value.length;
    if (paragraph.chars > budget.maxTextChars) xlsxTooLarge('Worksheet drawing paragraph exceeds its text budget.');
    shape!.bytes += Buffer.byteLength(JSON.stringify(value)) - 2;
    if (shape!.bytes + artifactBytes > budget.remaining('artifactBytes')) xlsxTooLarge('Worksheet drawing text exceeds its artifact budget.');
    paragraph.parts.push(value);
  };
  await readOfficeXml(archive, part, budget, {
    open(tag) {
      const parent = stack.at(-1);
      const depth = stack.push(tag);
      if (depth === 1) {
        if (tag.local !== 'wsDr' || !SHEET_DRAWING.has(tag.uri)) xlsxCorrupt('Worksheet drawing part has an invalid root element.');
        namespace = tag.uri;
      } else if (depth === 2) {
        const kind = tag.uri === namespace ? ANCHORS.get(tag.local) : undefined;
        if (kind) {
          budget.add('objects');
          anchor = { kind, from: {}, to: {} };
        } else partial = true;
      } else if (anchor && !shape) {
        if (coordinate && depth > 4) coordinate = undefined;
        if (depth === 4 && tag.uri === namespace && (tag.local === 'row' || tag.local === 'col' || tag.local === 'rowOff' || tag.local === 'colOff')) {
          const target = isSheetDrawing(parent, 'from') ? anchor.from : isSheetDrawing(parent, 'to') ? anchor.to : undefined;
          if (target) coordinate = { target, axis: tag.local, text: '' };
        }
        const anchorChild = depth === 3;
        const group = groups.at(-1);
        if (group && depth === group.depth + 2 && isSheetDrawing(parent, 'nvGrpSpPr') && isSheetDrawing(tag, 'cNvPr')) {
          group.hidden ||= enabled(tag, 'hidden');
        }
        const shapePosition = anchorChild || group?.depth === depth - 1;
        if (!shapePosition) return;
        if (isSheetDrawing(tag, 'sp')) {
          budget.add('objects');
          const record: WorksheetDrawingText = { anchor: anchor.kind, range: anchorRange(anchor), paragraphs: [] };
          if (group?.hidden) record.hidden = true;
          shape = { depth, record, selected: worksheetDrawingInRange(record, range), hasText: false, textBox: false, nodes: 1, bytes: 0 };
        } else if (isSheetDrawing(tag, 'grpSp')) {
          budget.add('objects');
          groups.push({ depth, hidden: group?.hidden ?? false });
        } else if (tag.uri !== namespace || !(anchorChild ? ANCHOR_METADATA : GROUP_METADATA).has(tag.local)) partial = true;
      } else if (shape) {
        if (shape.selected && ++shape.nodes > budget.maxObjects) xlsxTooLarge('Worksheet drawing shape exceeds its per-record object budget.');
        const offset = depth - shape.depth;
        if (offset === 2 && isSheetDrawing(parent, 'nvSpPr') && isSheetDrawing(tag, 'cNvPr')) {
          if (shape.selected) shape.record.name = attr(tag, 'name');
          if (enabled(tag, 'hidden')) shape.record.hidden = true;
        } else if (offset === 2 && isSheetDrawing(parent, 'nvSpPr') && isSheetDrawing(tag, 'cNvSpPr')) {
          shape.textBox = enabled(tag, 'txBox');
        } else if (isDrawing(tag, 'blipFill') || (offset === 2 && isSheetDrawing(parent, 'spPr')
          && (isDrawing(tag, 'custGeom') || (isDrawing(tag, 'prstGeom') && !(shape.textBox && attr(tag, 'prst') === 'rect'))))) {
          partial = true;
        } else if (offset === 2 && isSheetDrawing(parent, 'txBody') && isDrawing(tag, 'p')) {
          shape.paragraph = { parts: [], chars: 0 };
          if (shape.selected) shape.bytes += 3;
        } else if (shape.selected && shape.paragraph && offset === 3 && isDrawing(tag, 'br')) appendText('\n');
        else if (shape.paragraph && offset === 4 && isDrawing(tag, 't') && (isDrawing(parent, 'r') || isDrawing(parent, 'fld'))) {
          shape.textDepth = depth;
        }
      }
    },
    text(value) {
      if (shape?.textDepth === stack.length && value) {
        if (!shape.hasText && value.trim()) shape.hasText = true;
        if (shape.selected) appendText(value);
      }
      else if (coordinate && stack.length === 4) coordinate.text += value;
    },
    close() {
      const depth = stack.length;
      if (shape && depth === shape.depth) {
        if (shape.hasText) interpreted = true;
        else partial = true;
        if (shape.selected && shape.hasText) {
          artifactBytes += Buffer.byteLength(JSON.stringify(shape.record)) + 1;
          if (artifactBytes > budget.remaining('artifactBytes')) xlsxTooLarge('Worksheet drawing text exceeds its artifact budget.');
          textShapes.push(shape.record);
        }
        shape = undefined;
      } else if (shape?.paragraph && depth === shape.depth + 2) {
        if (shape.selected) shape.record.paragraphs.push(shape.paragraph.parts.join(''));
        shape.paragraph = undefined;
      } else if (shape?.textDepth === depth) shape.textDepth = undefined;
      else if (coordinate && depth === 4) {
        const value = /^[+-]?\d+$/.test(coordinate.text.trim()) ? Number(coordinate.text) : NaN;
        const { axis, target } = coordinate;
        if (axis === 'colOff' || axis === 'rowOff') {
          if (Number.isSafeInteger(value)) target[axis] = value;
        } else if (value >= 0 && value < COORDINATE_LIMITS[axis]) target[axis] = value + 1;
        coordinate = undefined;
      } else if (depth === 2) anchor = undefined;
      if (groups.at(-1)?.depth === depth) groups.pop();
      stack.pop();
    },
  }, signal);
  return { interpreted, partial, artifactBytes, drawing: { part, textShapes } };
}

export async function readWorksheetDrawingText(archive: XlsxZip, relationships: ReadonlyMap<string, XlsxRelationship>,
  objects: readonly WorksheetObject[], range: Rectangle | undefined, budget: WorkbookBudget, signal?: AbortSignal): Promise<void> {
  for (const object of objects) {
    if (object.type !== 'drawing' || !object.relationship) continue;
    const relation = relationships.get(object.relationship);
    if (!relation?.part || relationshipKind(relation) !== 'drawing') continue;
    const part = archive.physicalName(relation.part);
    if (!part) continue;
    try {
      const { interpreted, partial, artifactBytes, drawing } = await readDrawing(archive, part, range, budget, signal);
      if (!interpreted) continue;
      object.coverage = partial ? 'partial-shape-text' : 'shape-text';
      object.drawing = drawing;
      budget.add('artifactBytes', artifactBytes + Buffer.byteLength(part) + 64);
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
    }
  }
}
