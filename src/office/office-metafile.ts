import { aborted } from '../errors.js';
import { currentWindowsFontEnvironmentDigest, type MetafileFontReport } from './office-gdi-fonts.js';
import { rasterizeWindowsMetafileWithFonts } from './office-gdiplus.js';

const MAX_RECORDS = 100_000;
const MAX_PADDING = 1024 * 1024;
const ALLOWED_WMF_ESCAPES = new Set([0x000f, 0x0025, 0x0026]);

export function isStandardWmf(data: Buffer, at = 0): boolean {
  return data.length >= at + 4 && (data[at] === 1 || data[at] === 2) && data[at + 1] === 0 && data.readUInt16LE(at + 2) === 9;
}

export function visitWmf(data: Buffer, start: number, fail: (message: string) => never,
  visit?: (position: number, type: number, words: number) => void,
  officeArt?: { enhanced: (position: number, count: number) => void }): { end: number; padding: number; maximum: number } {
  if (data.length < start + 18 || !isStandardWmf(data, start)) return fail('WMF header is truncated or invalid.');
  const version = data.readUInt16LE(start + 4), words = data.readUInt32LE(start + 6);
  const maxRecord = data.readUInt32LE(start + 12), parameters = data.readUInt16LE(start + 16);
  const declaredEnd = start + words * 2;
  if (version !== 0x100 && version !== 0x300 || words < 12 || declaredEnd > data.length || parameters || maxRecord < 3) {
    return fail('WMF header is inconsistent.');
  }
  let position = start + 18, records = 0, actualMax = 0;
  while (position + 6 <= declaredEnd) {
    const size = data.readUInt32LE(position), type = data.readUInt16LE(position + 4), opcode = type & 0xff;
    if (++records > MAX_RECORDS || size < 3 || size > maxRecord || position + size * 2 > declaredEnd) {
      return fail('WMF record bounds are invalid.');
    }
    if (opcode === 0x26) {
      if (type !== 0x0626 || size < 5) return fail('WMF escape record is truncated or noncanonical.');
      const escape = data.readUInt16LE(position + 6), count = data.readUInt16LE(position + 8);
      if (!ALLOWED_WMF_ESCAPES.has(escape) || 10 + count > size * 2 || size * 2 - (10 + count) > 1) return fail('WMF escape record is not a bounded comment.');
      if (escape === 0x000f && count >= 4 && data.readUInt32LE(position + 10) === 0x43464d57) {
        if (!officeArt) return fail('WMF comment contains an embedded enhanced metafile.');
        officeArt.enhanced(position, count);
      }
    }
    visit?.(position, type, size);
    actualMax = Math.max(actualMax, size);
    position += size * 2;
    if (opcode !== 0) continue;
    const padding = data.length - position;
    if (type || size !== 3 || actualMax !== maxRecord && (!officeArt || maxRecord > words || position !== declaredEnd)
      || padding > MAX_PADDING) return fail('WMF end record is invalid.');
    for (let at = position; at < data.length; at++) if (data[at]) return fail('WMF contains unverified trailing data.');
    return { end: position, padding, maximum: actualMax };
  }
  return fail('WMF end record is missing.');
}

function wmfChecksum(data: Buffer): number {
  let checksum = 0;
  for (let at = 0; at < 20; at += 2) checksum ^= data.readUInt16LE(at);
  return checksum;
}

export function placeableWmf(data: Buffer, bounds: readonly number[], units = 1000): Buffer {
  const wrapped = Buffer.allocUnsafe(data.length + 22);
  wrapped.fill(0, 0, 22);
  wrapped.writeUInt32LE(0x9ac6cdd7);
  bounds.forEach((coordinate, index) => wrapped.writeInt16LE(coordinate, 6 + index * 2));
  wrapped.writeUInt16LE(units, 14);
  wrapped.writeUInt16LE(wmfChecksum(wrapped), 20);
  data.copy(wrapped, 22);
  wrapped.writeUInt32LE(data.length / 2, 28);
  return wrapped;
}

export function hasPlaceableWmfHeader(data: Buffer): boolean {
  return data.length >= 44 && data.readUInt32LE(0) === 0x9ac6cdd7 && data.readUInt16LE(4) === 0
    && data.readUInt32LE(16) === 0 && wmfChecksum(data) === data.readUInt16LE(20);
}

export function validatePlaceableWmf(data: Buffer, fail: (message: string) => never, visit?: Parameters<typeof visitWmf>[3]): number {
  if (!hasPlaceableWmfHeader(data)) {
    return fail('Placeable WMF header or checksum is invalid.');
  }
  return visitWmf(data, 22, fail, visit).end;
}

export interface EmfPreviewRepair {
  field: string;
  offset: number;
  original: number;
  value: number;
}

function walkEmfRecords(data: Buffer, fail: (message: string) => never, enforceDeclaredCount: boolean): { end: number; actualCount: number; declaredCount: number; extraOnlyDeleteObject: boolean } {
  if (data.length < 108) return fail('EMF header is truncated.');
  const header = data.readUInt32LE(4), end = data.readUInt32LE(48), count = data.readUInt32LE(52);
  if (header < 88 || header % 4 || header > end - 20 || end > data.length || count < 2 || count > MAX_RECORDS ||
    data.readUInt32LE(44) !== 0x10000 || data.readUInt16LE(58)) return fail('EMF header is inconsistent.');
  if (data.length - end > MAX_PADDING) return fail('EMF trailing data exceeds its budget.');
  for (let at = end; at < data.length; at++) if (data[at]) return fail('EMF contains unverified trailing data.');
  let position = header, extraOnlyDeleteObject = true;
  const limit = enforceDeclaredCount ? count : MAX_RECORDS;
  for (let index = 1; index < limit; index++) {
    if (position + 8 > end) return fail('EMF record header is truncated.');
    const type = data.readUInt32LE(position), size = data.readUInt32LE(position + 4);
    if (type < 2 || type > 122 || size < 8 || size % 4 || position + size > end) return fail('EMF record bounds are invalid.');
    if (type === 105 || type === 106 || type === 110) return fail('EMF contains a device escape or driver comment.');
    if (type === 70) validateEmfComment(data, position, size, fail);
    if (type === 14) {
      const actualCount = index + 1;
      if ((enforceDeclaredCount && actualCount !== count) || position + size !== end || size < 20 || data.readUInt32LE(end - 4) !== size) {
        return fail('EMF end record is inconsistent.');
      }
      const palette = data.readUInt32LE(position + 8), offset = data.readUInt32LE(position + 12);
      if (palette && (offset < 16 || offset + palette * 4 + 4 > size)) return fail('EMF end record palette is invalid.');
      return { end, actualCount, declaredCount: count, extraOnlyDeleteObject };
    }
    // Any record emitted at or after the declared EOF slot must be a GDI handle cleanup (EMR_DELETEOBJECT).
    if (!enforceDeclaredCount && index + 1 >= count && !(type === 40 && size === 12)) extraOnlyDeleteObject = false;
    position += size;
  }
  return fail('EMF end record is missing.');
}

// Some writers leave the redundant EMR_EOF.SizeLast word zero or append
// trailing EMR_DELETEOBJECT cleanup records before EMR_EOF without
// incrementing EMR_HEADER.nRecords. Reconstruct only those verified
// header/trailer fields and still run the full record walk on the copy.
export function emfPreviewRepair(data: Buffer): { data: Buffer; repair?: EmfPreviewRepair } {
  const end = data.length;
  if (end < 108 || end > 16 * 1024 * 1024 || data.readUInt32LE(0) !== 1 || data.readUInt32LE(40) !== 0x464d4520) {
    return { data };
  }
  if (data.readUInt32LE(48) === end && data.readUInt32LE(end - 20) === 14 && data.readUInt32LE(end - 16) === 20
    && data.readUInt32LE(end - 12) === 0 && [0, 16].includes(data.readUInt32LE(end - 8)) && data.readUInt32LE(end - 4) === 0) {
    const copy = Buffer.from(data);
    copy.writeUInt32LE(20, end - 4);
    return { data: copy, repair: { field: 'EMR_EOF.SizeLast', offset: end - 4, original: 0, value: 20 } };
  }
  const declaredEnd = data.readUInt32LE(48);
  if (declaredEnd <= end && declaredEnd >= 108) {
    const rejected = Symbol();
    const fail = (): never => { throw rejected; };
    try {
      const { actualCount, declaredCount, extraOnlyDeleteObject } = walkEmfRecords(data, fail, false);
      if (actualCount > declaredCount && extraOnlyDeleteObject && actualCount <= MAX_RECORDS) {
        const copy = Buffer.from(data);
        copy.writeUInt32LE(actualCount, 52);
        return { data: copy, repair: { field: 'EMR_HEADER.nRecords', offset: 52, original: declaredCount, value: actualCount } };
      }
    } catch (error) {
      if (error !== rejected) throw error;
    }
  }
  return { data };
}

export function emfPreviewData(data: Buffer): Buffer {
  return emfPreviewRepair(data).data;
}

export function validateEmf(data: Buffer, fail: (message: string) => never): number {
  return walkEmfRecords(data, fail, true).end;
}

function validateEmfComment(data: Buffer, at: number, size: number, fail: (message: string) => never) {
  if (size < 16) return fail('EMF comment is truncated.');
  const bytes = data.readUInt32LE(at + 8), kind = data.readUInt32LE(at + 12);
  if (bytes < 4 || bytes > size - 12 || size - 12 - bytes > 3) return fail('EMF comment bounds are invalid.');
  if (kind === 0x2b464d45) {
    const end = at + 12 + bytes;
    let position = at + 16, records = 0;
    while (position < end) {
      if (position + 12 > end || ++records > MAX_RECORDS) return fail('EMF+ comment record header is invalid.');
      const type = data.readUInt16LE(position), length = data.readUInt32LE(position + 4), payload = data.readUInt32LE(position + 8);
      if (type < 0x4001 || type > 0x403a || length % 4 || length < 12 || length > end - position || payload > length - 12) {
        return fail('EMF+ comment record bounds are invalid.');
      }
      position += length;
    }
  } else if (kind === 0x43494447) {
    if (bytes < 8) return fail('EMF public comment contains unsupported embedded data.');
    const publicId = data.readUInt32LE(at + 16);
    if (publicId === 0x80000001) {
      if (bytes < 24) return fail('EMF embedded WMF comment is truncated.');
      const version = data.readUInt16LE(at + 20), reserved = data.readUInt16LE(at + 22);
      const flags = data.readUInt32LE(at + 28), wmfSize = data.readUInt32LE(at + 32);
      if ((version !== 0x0100 && version !== 0x0300) || reserved || flags || 24 + wmfSize > bytes || bytes - (24 + wmfSize) > 3) {
        return fail('EMF embedded WMF comment bounds are invalid.');
      }
      visitWmf(data.subarray(at + 36, at + 36 + wmfSize), 0, fail);
    } else if (publicId === 0x40000004) {
      // MS-EMF 2.3.3.4.2 EMR_COMMENT_MULTIFORMATS: OutputRect (16B) + CountFormats (4B) + EmrFormat[CountFormats] (16B each).
      if (bytes < 28) return fail('EMF multiformats comment is truncated.');
      const countFormats = data.readUInt32LE(at + 36);
      const tableEnd = 28 + countFormats * 16;
      if (countFormats < 1 || countFormats > 64 || tableEnd > bytes) return fail('EMF multiformats comment bounds are invalid.');
      for (let i = 0; i < countFormats; i++) {
        const entry = at + 40 + i * 16;
        const sizeData = data.readUInt32LE(entry + 8), offData = data.readUInt32LE(entry + 12);
        if (offData < tableEnd || offData + sizeData > bytes) return fail('EMF multiformats entry bounds are invalid.');
      }
    } else if (publicId !== 2 && publicId !== 3) {
      return fail('EMF public comment contains unsupported embedded data.');
    }
  } else if (kind === 0) return fail('EMF spool data is unsupported.');
}

export class WindowsMetafileRenderer {
  private readonly cache = new Map<string, { png: Buffer; fontReport: MetafileFontReport }>();
  private cachedBytes = 0;

  constructor(private readonly signal?: AbortSignal, private readonly cacheBytes = 0) {}

  dispose() {
    this.cache.clear();
    this.cachedBytes = 0;
  }

  async render(source: () => Buffer, width: number, height: number, maxBytes: number, sourceSha256: string): Promise<{ png: Buffer; fontReport: MetafileFontReport }> {
    aborted(this.signal);
    const envBefore = currentWindowsFontEnvironmentDigest();
    const keyBefore = `${sourceSha256}:${width}:${height}:${maxBytes}:${envBefore}`;
    const cached = this.cache.get(keyBefore);
    if (cached) {
      this.cache.delete(keyBefore);
      this.cache.set(keyBefore, cached);
      return cached;
    }
    const result = await rasterizeWindowsMetafileWithFonts(source(), width, height, maxBytes);
    aborted(this.signal);
    const keyAfter = `${sourceSha256}:${width}:${height}:${maxBytes}:${result.fontReport.fontEnvironmentDigest}`;
    if (result.png.length <= this.cacheBytes) {
      while (this.cachedBytes + result.png.length > this.cacheBytes || this.cache.size >= 128) {
        const oldest = this.cache.keys().next().value!;
        this.cachedBytes -= this.cache.get(oldest)!.png.length;
        this.cache.delete(oldest);
      }
      this.cache.set(keyAfter, result);
      this.cachedBytes += result.png.length;
    }
    return result;
  }
}
