import type { OfficeBox } from './office-reading-order.js';
import type { ShapeConnector } from './shape-graph.js';
import { inflateSync } from 'node:zlib';
import { DocumentError } from '../errors.js';
import { officeImageCrop, OFFICE_CROP_UNITS } from './office-image-crop.js';

// MS-ODRAW MSOSPT. Normalize only known presets into the DrawingML names
// used by the shared diagram projection, leaving other presets in the source.
const shapePresets = new Map<number, string>([
  [1, 'rect'], [2, 'roundRect'], [3, 'ellipse'], [4, 'diamond'], [7, 'parallelogram'], [8, 'trapezoid'], [9, 'hexagon'],
  [20, 'line'], [22, 'can'], [75, 'pic'],
  [85, 'leftBracket'], [86, 'rightBracket'], [87, 'leftBrace'], [88, 'rightBrace'], [109, 'flowChartProcess'], [110, 'flowChartDecision'],
  [111, 'flowChartInputOutput'], [112, 'flowChartPredefinedProcess'], [114, 'flowChartDocument'],
  [116, 'flowChartTerminator'], [117, 'flowChartPreparation'], [120, 'flowChartConnector'],
  [132, 'flowChartMagneticDisk'], [202, 'textbox'],
]);

export const drawingFlag = (bits: number, flag: number, fallback: boolean) =>
  bits & (flag << 16) ? !!(bits & flag) : fallback;

export function binaryShapePreset(type: number) { return shapePresets.get(type); }

export interface ArtStream {
  size: number;
  read(offset: number, count: number): Buffer;
}

export interface ArtRecord { flags: number; kind: number; body: number; end: number }
export function artBuffer(data: Buffer): ArtStream {
  return { size: data.length, read: (at, size) => data.subarray(at, at + size) };
}

export function artRecord(stream: ArtStream, position: number, end = stream.size): ArtRecord | undefined {
  if (position < 0 || position + 8 > end || end > stream.size) return;
  const data = stream.read(position, 8), body = position + 8, stop = body + data.readUInt32LE(4);
  if (stop <= end) return { flags: data.readUInt16LE(), kind: data.readUInt16LE(2), body, end: stop };
}

export function* artChildren(stream: ArtStream, parent: ArtRecord, limit = 100_000): Generator<ArtRecord> {
  for (let pos = parent.body; pos < parent.end;) {
    if (--limit < 0) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Office drawing record count exceeds its budget.');
    const child = artRecord(stream, pos, parent.end);
    if (!child) throw new DocumentError('DOCUMENT_CORRUPT', 'Incomplete Office drawing record.');
    yield child;
    pos = child.end;
  }
}

export interface ArtProperties {
  values: Map<number, number>;
  strings: Map<number, string>;
  vertices?: Buffer;
  segments?: Buffer;
  invalidGeometry?: true;
}

export function binaryArtProperties(stream: ArtStream, records: Iterable<ArtRecord>, geometry = false): ArtProperties {
  const result: ArtProperties = { values: new Map(), strings: new Map() };
  const { values, strings } = result;
  for (const record of records) {
    if (![0xf00b, 0xf121, 0xf122].includes(record.kind) || (record.flags & 15) !== 3) continue;
    const count = record.flags >>> 4;
    let offset = record.body + 6 * count;
    if (offset > record.end) {
      if (geometry) result.invalidGeometry = true;
      continue;
    }
    const table = stream.read(record.body, 6 * count);
    for (let i = 0; i < count; i++) {
      const field = table.readUInt16LE(i * 6), id = field & 0x3fff, value = table.readUInt32LE(i * 6 + 2);
      if (field & 0x8000) {
        let length = value;
        // Truncated POINT arrays may advertise just the four-byte elements.
        // The six-byte IMsoArray header still occupies space before the next
        // complex property. Match the exact count and packing before advancing.
        if (id === 0x145 && value > 0 && offset + 6 <= record.end) {
          const array = stream.read(offset, 6);
          if (array.readUInt16LE(4) === 0xfff0 && array.readUInt16LE() * 4 === value) length += 6;
        }
        if (offset + length > record.end) {
          if (geometry) result.invalidGeometry = true;
          break;
        }
        if (geometry && length && (id === 0x145 || id === 0x146)) {
          const key = id === 0x145 ? 'vertices' : 'segments';
          if (result[key] || length > 32774) result.invalidGeometry = true;
          else result[key] = stream.read(offset, length);
        }
        if ((id === 0x380 || id === 0x381) && value && value % 2 === 0 && value <= 8192) {
          strings.set(id, stream.read(offset, value).toString('utf16le').replace(/\0+$/u, ''));
        }
        offset += length;
      } else if (!values.has(id)) values.set(id, value);
    }
    if (geometry && offset !== record.end) result.invalidGeometry = true;
  }
  return result;
}

// A patterned or tiled fill can reference a tiny brush in the same BStore.
// It is part of the shape's appearance, not a standalone picture.
export function binaryPicture({ values }: ArtProperties) {
  const index = values.get(0x104) || (values.get(0x180) === 3 && values.get(0x186));
  return index && index !== 0xffffffff ? index : undefined;
}

export function binaryCrop(props: ArtProperties) {
  return officeImageCrop([0x102, 0x100, 0x103, 0x101].map(id =>
    Math.round(((props.values.get(id) ?? 0) | 0) * OFFICE_CROP_UNITS / 65536)));
}

export interface OfficeArtFrame { bounds: number[]; width: number; height: number }
type Blip = { frame?: OfficeArtFrame; stream: ArtStream; offset: number; size: number; packed: number; deflate: boolean; type: number };

const kinds = new Map([
  [0xf01a, 0x3d4], [0xf01b, 0x216], [0xf01c, 0x542], [0xf01d, 0x46a],
  [0xf01e, 0x6e0], [0xf01f, 0x7a8], [0xf029, 0x6e4], [0xf02a, 0x6e2],
]);

function blip(stream: ArtStream, at: number, length: number): Blip | undefined {
  if (at + length > stream.size || length < 25) return;
  const header = stream.read(at, 8);
  const type = header.readUInt16LE(2), flags = header.readUInt16LE(0), instance = flags >>> 4;
  const key = kinds.get(type);
  if (flags & 15 || !key || header.readUInt32LE(4) !== length - 8 || ((instance & ~1) !== key
    && !(type === 0xf01d && (instance & ~1) === 0x6e2))) return;
  const start = at + 8 + (instance & 1 ? 32 : 16);
  if (type > 0xf01c) {
    const size = at + length - start - 1;
    if (size > 0) return { stream, type, offset: start + 1, packed: size, size, deflate: false };
    return;
  }
  if (start + 34 >= at + length) return;
  const meta = stream.read(start, 34);
  const size = meta.readUInt32LE(0), packed = meta.readUInt32LE(28), compression = meta[32]!;
  if (!size || start + 34 + packed !== at + length || compression !== 0 && compression !== 0xfe
    || compression === 0xfe && size !== packed) return;
  const frame = meta[33] === 0xfe ? { bounds: [4, 8, 12, 16].map(i => meta.readInt32LE(i)),
    width: meta.readInt32LE(20), height: meta.readInt32LE(24) } : undefined;
  return { stream, type, offset: start + 34, size, packed, deflate: compression === 0, frame };
}

// Keep the 1-based BStore order, including invalid entries. Resolve delayed
// offsets into the Pictures stream only when the owner actually uses a BLIP.
export class BinaryPictures {
  private readonly parts = new Map<string, Blip>();
  private readonly entries: (string | undefined)[] = [];
  constructor(private readonly budget: number) {}
  private bytes = 0;
  private readonly small = new Map<string, Buffer>();
  private retained = 0;

  register(owner: ArtStream, entry: ArtRecord, pictures?: ArtStream) {
    const n = this.entries.push(undefined);
    if (kinds.has(entry.kind)) {
      const image = blip(owner, entry.body - 8, entry.end - entry.body + 8);
      if (image) return this.assign(n, image);
      return;
    }
    if (entry.kind !== 0xf007 || (entry.flags & 15) !== 2 || entry.end - entry.body < 36) return;
    const fbse = owner.read(entry.body, 36);
    const size = fbse.readUInt32LE(20), delay = fbse.readUInt32LE(28);
    const start = entry.body + 36 + fbse[33]!;
    const image = start + size === entry.end ? blip(owner, start, size)
      : start === entry.end && pictures && delay !== 0xffffffff ? blip(pictures, delay, size) : undefined;
    if (image) return this.assign(n, image);
  }

  private assign(n: number, image: Blip) {
    const part = 'BStore/' + n;
    this.entries[n - 1] = part;
    this.parts.set(part, image);
    return part;
  }

  part(index: number) { return this.entries[index - 1]; }
  physicalName(key: string) { return this.parts.has(key) ? key : undefined; }
  size(key: string) { return this.parts.get(key)?.size; }
  wmfFrame(key: string) {
    const part = this.parts.get(key);
    if (part?.type === 0xf01b) return part.frame;
  }
  equationMetafile(key: string) {
    const part = this.parts.get(key);
    if (!part || part.type !== 0xf01b && part.type !== 0xf01a || part.size > 64 * 1024) return;
    try { return this.readSync(key, 64 * 1024); }
    catch (error) { if (!(error instanceof DocumentError)) throw error; }
  }

  readSync(key: string, maximum: number): Buffer {
    const known = this.small.get(key);
    if (known && known.length <= maximum) return known;
    const entry = this.parts.get(key);
    if (!entry) throw new DocumentError('DOCUMENT_CORRUPT', 'Unavailable Office drawing image.');
    const { stream, offset, size, packed, deflate } = entry;
    if (size > maximum || Math.max(packed, size) > this.budget - this.bytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Drawing image exceeds its expansion budget.');
    }
    this.bytes += Math.max(packed, size);
    const raw = stream.read(offset, packed);
    if (!deflate) return raw;
    try {
      const result = inflateSync(raw, { maxOutputLength: size });
      if (result.length === size) {
        if (size <= 64 * 1024 && this.retained + size <= Math.min(this.budget, 8 * 1024 * 1024)) {
          this.small.set(key, result);
          this.retained += size;
        }
        return result;
      }
    } catch (error) {
      if (!/^Z_|^ERR_BUFFER_TOO_LARGE$/u.test(String((error as NodeJS.ErrnoException).code))) throw error;
    }
    throw new DocumentError('DOCUMENT_CORRUPT', 'Invalid compressed Office drawing image.');
  }
}

export function drawingProperties(stream: ArtStream, shape: ArtRecord,
  records = [...artChildren(stream, shape, 1024)], geometry = false) {
  const fsp = records.filter(field => field.kind === 0xf00a);
  if (fsp.length !== 1 || fsp[0]!.end - fsp[0]!.body !== 8) return;
  const fields = stream.read(fsp[0]!.body, 8), flags = fields.readUInt32LE(4);
  if (flags & 8) return;
  const props = binaryArtProperties(stream, records, geometry);
  const bits = props.values.get(0x3bf) ?? 0;
  return { props, flags, id: fields.readUInt32LE(), type: fsp[0]!.flags >>> 4, hidden: (bits & 0x20002) === 0x20002 };
}

const arrows = [undefined, 'triangle', 'stealth', 'diamond', 'oval', 'arrow'];
export function binaryLineEnd(value?: number) { return arrows[value ?? 0]; }
export function lineEndIndex(type?: string) { return arrows.indexOf(type === 'none' ? undefined : type); }

export function drawingConnectors(shapes: readonly { id: number; source: string; hidden: boolean; props: ArtProperties }[],
  rules: readonly Buffer[], labels?: ReadonlyMap<number, string>) {
  const connectors: ShapeConnector[] = [];
  const byId = new Map<number, typeof shapes[number] | null>();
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
      head: binaryLineEnd(edge.props.values.get(0x1d0)), tail: binaryLineEnd(edge.props.values.get(0x1d1)),
      ...(edge.props.values.get(0x1ce) && { dash: 'dashed' }), label: labels?.get(id) });
  }
  return { ids, connectors };
}

export interface OfficeArtTransform { group: OfficeBox; outer: OfficeBox }

// The outer rectangle is directed. Keeping the endpoints in source order
// preserves reflections and also permits horizontal/vertical line segments.
export function mapOfficeArtBounds(child: OfficeBox, transform: OfficeArtTransform): OfficeBox | undefined {
  const [gx0, gy0, gx1, gy1] = transform.group;
  const [px0, py0, px1, py1] = transform.outer;
  const gw = gx1 - gx0, gh = gy1 - gy0;
  if (gw <= 0 || gh <= 0 || px1 === px0 || py1 === py0) return;
  const mapX = (x: number) => px0 + ((x - gx0) / gw) * (px1 - px0);
  const mapY = (y: number) => py0 + ((y - gy0) / gh) * (py1 - py0);
  const result: OfficeBox = [mapX(child[0]), mapY(child[1]), mapX(child[2]), mapY(child[3])];
  if (result.every(Number.isFinite)) return result;
}

export function drawingFrame(stream: ArtStream, records: ArtRecord[], group: boolean): OfficeBox | undefined {
  const matches = records.filter(atom => atom.kind === (group ? 0xf009 : 0xf00f));
  const record = matches[0];
  if (matches.length !== 1 || !record || record.flags !== (group ? 1 : 0) || record.end - record.body !== 16) return;
  const data = stream.read(record.body, 16);
  return [data.readInt32LE(0), data.readInt32LE(4), data.readInt32LE(8), data.readInt32LE(12)];
}
