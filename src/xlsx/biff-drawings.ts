import type { Rectangle, WorkbookComment, WorksheetDrawingAnchor, WorksheetDrawingChart,
  WorksheetDrawingText, WorksheetObject } from '../grid-types.js';
import { columnName, worksheetDrawingInRange } from '../grid.js';
import { DocumentError } from '../errors.js';
import { artBuffer, artChildren, artRecord, binaryPicture, BinaryPictures, drawingConnectors, binaryShapePreset,
  drawingProperties, type ArtRecord, type ArtStream } from '../office/binary-art.js';
import { corruptLegacy } from '../office/legacy-office-errors.js';
import { filterButton } from './biff-annotations.js';
import { BOF, EOF, requireBytes, type BiffRecord } from './biff-records.js';
import { decodeBiffBytes } from './legacy-xls.js';
import { biffString, textObjectString } from './biff-strings.js';
import type { WorksheetFigures } from './xlsx-rich-images.js';
import type { WorkbookBudget } from './xlsx-budget.js';
import { drawingAnchor } from './xlsx-drawings.js';
import { contains } from './xlsx-sheet.js';

export function pictureStore(parts: Buffer[], maximum: number) {
  const pictures = new BinaryPictures(maximum);
  if (parts.length) {
    const stream = artBuffer(parts.length === 1 ? parts[0]! : Buffer.concat(parts));
    const root = artRecord(stream, 0);
    if (root?.kind === 0xf000 && root.end === stream.size) {
      try {
        for (const child of artChildren(stream, root)) if (child.kind === 0xf001) {
          for (const entry of artChildren(stream, child)) pictures.register(stream, entry);
        }
      } catch (error) { drawingError(error); }
    }
  }
  return pictures;
}

// Damaged optional drawing records leave the cells readable. Resource
// budgets and cancellation errors still terminate the operation.
function drawingError(error: unknown) {
  if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
}

function cellAnchor(stream: ArtStream, record: ArtRecord) {
  if (record.end - record.body !== 18) return;
  const data = stream.read(record.body, 18);
  const point = (at: number) => ({ col: data.readUInt16LE(at) + 1, row: data.readUInt16LE(at + 4) + 1,
    colOff: data.readInt16LE(at + 2), rowOff: data.readInt16LE(at + 6) });
  const from = point(2), to = point(10);
  if (from.col > 256 || to.col > 256) return;
  const anchor = drawingAnchor({ kind: 'two-cell', from, to });
  if (anchor.range) return anchor;
}

export interface ChartSubstream { records: BiffRecord[]; chart: WorksheetDrawingChart; sheet: string }
interface ObjectInfo { kind: number; id: number; button: boolean; chart?: BiffRecord[] }
interface Note { row: number; col: number; author?: string; id: number }
type Drawing = NonNullable<WorksheetObject['drawing']>;
type Shape = NonNullable<ReturnType<typeof drawingProperties>> & { source: string; text: WorksheetDrawingText };

// In BIFF8 the Escher stream is interrupted at ClientData and ClientTextbox
// boundaries. OBJ and TxO belong to the record ending at exactly that byte
// position. A missing object must never shift the remaining associations.
export class BiffDrawings {
  private readonly parts: Buffer[] = [];
  private bytes = 0;
  private readonly objects = new Map<number, ObjectInfo | null>();
  private readonly texts = new Map<number, string | null>();
  private readonly notes: Note[] = [];
  private readonly noteTexts = new Map<number, string | null>();
  private active?: ObjectInfo;
  private pending?: { row: number; col: number; missing: number; parts: Buffer[] };
  private nested?: BiffRecord[];
  private partial = false;

  constructor(private readonly budget: WorkbookBudget, private readonly figures: WorksheetFigures, private readonly selected?: Rectangle) {}

  drawing(chunks: Buffer[]) {
    for (const chunk of chunks) {
      this.bytes += chunk.length;
      this.parts.push(chunk);
    }
  }

  object(data: Buffer) {
    this.budget.add('objects');
    this.active = undefined;
    if (data.length < 22 || data.readUInt16LE() !== 0x15 || data.readUInt16LE(2) !== 18 || this.objects.has(this.bytes)) {
      this.partial = true;
      this.objects.set(this.bytes, null);
      return;
    }
    const kind = data.readUInt16LE(4), id = data.readUInt16LE(6);
    this.active = { kind, id, button: filterButton(data) };
    this.objects.set(this.bytes, this.active);
  }

  chartRecord(record: BiffRecord) {
    if (record.type === BOF) {
      if (this.active?.kind !== 5 || this.active.chart || record.data.length < 4 || record.data.readUInt16LE(2) !== 0x20) return;
      this.active.chart = this.nested = [];
    }
    if (!this.nested) return;
    this.budget.add('objects');
    this.nested.push(record);
    if (record.type === EOF) this.nested = undefined;
  }

  text(data: Buffer, chunks: Buffer[]) {
    try {
      const value = textObjectString(data, chunks, this.budget);
      this.texts.set(this.bytes, this.texts.has(this.bytes) ? null : value);
    } catch (error) { drawingError(error); this.partial = true; }
  }

  // BIFF5 stores the note bytes directly. A long note continues in
  // additional NOTE records with row 0xffff, possibly inside a DBCS pair.
  legacyNote(data: Buffer, codepage?: number, measure?: (area: Rectangle) => void) {
    this.budget.add('objects');
    try {
      requireBytes(data, 6);
      const row = data.readUInt16LE(0) + 1, col = data.readUInt16LE(2) + 1, size = data.readUInt16LE(4);
      if (row !== 65536) {
        if (this.pending) this.partial = true;
        if (col > 256 || row > 16384) corruptLegacy('Invalid BIFF5 note location.');
        this.pending = { row, col, missing: size, parts: [] };
      } else if (size !== data.length - 6 || !size) corruptLegacy('Invalid BIFF5 note continuation.');
      const note = this.pending;
      if (!note || data.length - 6 > note.missing) corruptLegacy('Invalid BIFF5 note length.');
      note.parts.push(data.subarray(6));
      note.missing -= data.length - 6;
      if (note.missing) return;
      this.pending = undefined;
      if (measure) return measure({ firstRow: note.row, lastRow: note.row, firstCol: note.col, lastCol: note.col });
      if (this.selected && !contains(this.selected, note.row, note.col)) return;
      const text = decodeBiffBytes(Buffer.concat(note.parts), codepage);
      this.budget.add('sharedStringBytes', Buffer.byteLength(text));
      const id = -1 - this.notes.length;
      this.noteTexts.set(id, text);
      this.notes.push({ row: note.row, col: note.col, id });
    } catch (error) { drawingError(error); this.pending = undefined; this.partial = true; }
  }

  note(data: Buffer, measure?: (area: Rectangle) => void) {
    this.budget.add('objects');
    try {
      requireBytes(data, 10);
      const row = data.readUInt16LE(0) + 1, col = data.readUInt16LE(2) + 1;
      if (col > 256) corruptLegacy('Invalid BIFF comment column.');
      if (measure) return measure({ firstRow: row, lastRow: row, firstCol: col, lastCol: col });
      if (this.selected && !contains(this.selected, row, col)) return;
      const author = biffString(data, 10, data.readUInt16LE(8), 0x600);
      this.notes.push({ row, col, id: data.readUInt16LE(6), ...(author && { author }) });
    } catch (error) { drawingError(error); this.partial = true; }
  }

  finish(sheet: string, offset: number, filters: number, pictures: BinaryPictures, charts: ChartSubstream[]) {
    if (this.pending) this.partial = true;
    const drawing: Drawing = { part: 'Worksheet/' + offset, textShapes: [] };
    const comments = new Map<string, WorkbookComment[]>(), shapes: Shape[] = [], rules: Buffer[] = [];
    const stream = artBuffer(Buffer.concat(this.parts, this.bytes));
    let order = 0;
    const group = (parent: ArtRecord, depth: number, owner?: number, inherited?: WorksheetDrawingAnchor) => {
      if (depth > this.budget.maxDepth) throw new DocumentError('DOCUMENT_TOO_LARGE', 'BIFF drawing nesting exceeds its budget.');
      for (const entry of artChildren(stream, parent)) {
        if (entry.kind === 0xf003) { group(entry, depth + 1, owner, inherited); continue; }
        if (entry.kind !== 0xf004) continue;
        this.budget.add('objects');
        const records = [...artChildren(stream, entry, 1024)];
        const shape = drawingProperties(stream, entry, records);
        if (!shape || shape.flags & 4) continue; // top-level drawing patriarch
        const client = records.find(r => r.kind === 0xf011), box = records.find(r => r.kind === 0xf00d);
        const object = client && this.objects.get(client.end), label = box && this.texts.get(box.end);
        if (object?.button && filters) continue;
        if (object?.kind === 0x19) {
          const id = object.id;
          this.noteTexts.set(id, this.noteTexts.has(id) ? null : label ?? null);
          continue;
        }
        const position = records.find(r => r.kind === 0xf010);
        const location = position ? cellAnchor(stream, position) : inherited;
        const anchor: WorksheetDrawingAnchor = { ...(location ?? { anchor: 'absolute' }), sourceOrder: ++order,
          ...((shape.hidden || inherited?.hidden) && { hidden: true }) };
        if (shape.flags & 1) {
          inherited = anchor;
          owner = shape.id;
          continue;
        }
        const index = binaryPicture(shape.props);
        const target = index ? pictures.part(index) : undefined;
        if (target && object?.kind !== 5) this.figures.number(target);
        if (!location) this.partial = true;
        if (!worksheetDrawingInRange(anchor, this.selected)) continue;
        const name = shape.props.strings.get(0x380), description = shape.props.strings.get(0x381);
        if (object?.kind === 5) {
          const chart: WorksheetDrawingChart = { ...anchor, name };
          (drawing.charts ??= []).push(chart);
          if (object.chart) charts.push({ records: object.chart, chart, sheet });
          else this.partial = true;
          continue;
        }
        if (index || object?.kind === 8) {
          (drawing.pictures ??= []).push({ ...anchor, name, description, target });
          if (!target) this.partial = true;
          if (!label) continue;
        }
        const text: WorksheetDrawingText = { ...anchor, shapeId: shape.id, group: owner, name, geometry: binaryShapePreset(shape.type),
          paragraphs: label ? label.split(/\r\n?|\n/u) : [] };
        shapes.push({ ...shape, hidden: !!anchor.hidden, source: 'shape-' + shape.id, text });
      }
    };
    if (this.parts.length) {
      try {
        const root = artRecord(stream, 0);
        if (!root || root.kind !== 0xf002 || root.end !== stream.size) corruptLegacy('Invalid BIFF drawing stream.');
        for (const item of artChildren(stream, root)) {
          if (item.kind === 0xf003) group(item, 1);
          if (item.kind === 0xf005) for (const rule of artChildren(stream, item)) {
            if (rule.kind === 0xf012 && rule.end - rule.body === 24) rules.push(stream.read(rule.body, 24));
          }
        }
      } catch (error) { drawingError(error); this.partial = true; }
    } else if (this.objects.size) this.partial = true;
    const { connectors } = drawingConnectors(shapes, rules);
    const edges = new Map(connectors.map(c => [c.sourceObject, c]));
    for (const { text, source } of shapes) {
      const connector = edges.get(source);
      if (connector) text.connector = connector;
      if (connectors.length || text.paragraphs.length) drawing.textShapes.push(text);
      else this.partial = true;
    }
    for (const { id, row, col, author } of this.notes) {
      const text = this.noteTexts.get(id);
      if (typeof text !== 'string') { this.partial = true; continue; }
      const name = columnName(col) + row;
      const items = comments.get(name) ?? [];
      items.push({ kind: 'note', text, ...(author && { author }) });
      comments.set(name, items);
    }
    const objects: WorksheetObject[] = [];
    if (this.partial || drawing.textShapes.length || drawing.pictures?.length || drawing.charts?.length) {
      this.budget.add('artifactBytes', Buffer.byteLength(JSON.stringify(drawing)));
      objects.push({ type: 'drawing', relationship: null, coverage: this.partial ? 'partial-drawing' : 'drawing-content', drawing });
    }
    return { objects, comments };
  }
}
