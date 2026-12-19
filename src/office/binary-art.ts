import { inflateSync } from 'node:zlib';
import { DocumentError } from '../errors.js';
import { officeImageCrop, OFFICE_CROP_UNITS } from './office-image-crop.js';

export interface ArtStream {
  size: number;
  read(offset: number, count: number): Buffer;
}

interface ArtRecord { flags: number; kind: number; body: number; end: number }
export interface ArtProperties {
  values: Map<number, number>;
  strings: Map<number, string>;
}

export function binaryArtProperties(stream: ArtStream, records: Iterable<ArtRecord>) {
  const values = new Map<number, number>(), strings = new Map<number, string>();
  for (const record of records) {
    if (![0xf00b, 0xf121, 0xf122].includes(record.kind) || (record.flags & 15) !== 3) continue;
    const count = record.flags >>> 4;
    let offset = record.body + 6 * count;
    if (offset > record.end) continue;
    const table = stream.read(record.body, 6 * count);
    for (let i = 0; i < count; i++) {
      const field = table.readUInt16LE(i * 6), id = field & 0x3fff, value = table.readUInt32LE(i * 6 + 2);
      if (field & 0x8000) {
        if (offset + value > record.end) break;
        if ((id === 0x380 || id === 0x381) && value && value % 2 === 0 && value <= 8192) {
          strings.set(id, stream.read(offset, value).toString('utf16le').replace(/\0+$/u, ''));
        }
        offset += value;
      } else if (!values.has(id)) values.set(id, value);
    }
  }
  return { values, strings };
}

export function binaryCrop(props: ArtProperties) {
  return officeImageCrop([0x102, 0x100, 0x103, 0x101].map(id =>
    Math.round(((props.values.get(id) ?? 0) | 0) * OFFICE_CROP_UNITS / 65536)));
}

type Blip = { stream: ArtStream; offset: number; size: number; packed: number; deflate: boolean; type: number };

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
  return { stream, type, offset: start + 34, size, packed, deflate: compression === 0 };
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
    if (entry.kind !== 0xf007 || (entry.flags & 15) !== 2 || entry.end - entry.body < 36) return;
    const fbse = owner.read(entry.body, 36);
    const size = fbse.readUInt32LE(20), delay = fbse.readUInt32LE(28);
    const start = entry.body + 36 + fbse[33]!;
    const image = start + size === entry.end ? blip(owner, start, size)
      : start === entry.end && pictures && delay !== 0xffffffff ? blip(pictures, delay, size) : undefined;
    if (!image) return;
    const part = 'BStore/' + n;
    this.entries[n - 1] = part;
    this.parts.set(part, image);
  }

  part(index: number) { return this.entries[index - 1]; }
  physicalName(key: string) { return this.parts.has(key) ? key : undefined; }
  size(key: string) { return this.parts.get(key)?.size; }
  equationWmf(key: string) {
    const part = this.parts.get(key);
    if (!part || part.type !== 0xf01b || part.size > 64 * 1024) return;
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
