import { open } from 'node:fs/promises';

export const SFNT_TRUETYPE = 0x00010000;
export const SFNT_CFF = 0x4f54544f;
export const SFNT_APPLE = 0x74727565;
export const TTC_TAG = 0x74746366;

const TAG_CMAP = 0x636d6170;
const TAG_NAME = 0x6e616d65;
const TAG_OS2 = 0x4f532f32;
const MAX_COLLECTION_FACES = 256;
const MAX_TABLES = 256;
const MAX_METADATA_TABLE_BYTES = 2 * 1024 * 1024;

export type FontContainerKind = 'ttf' | 'otf' | 'ttc' | 'woff' | 'woff2';
export type FontEmbeddingPermission = 'installable' | 'restricted-license' | 'preview-and-print' | 'editable';

export interface SfntTableEntry {
  tag: number;
  checksum: number;
  offset: number;
  length: number;
}

export interface SfntNameSet {
  families: string[];
  fullNames: string[];
  postScriptNames: string[];
}

export interface SfntOs2Info {
  weight: number;
  italic: boolean;
  bold: boolean;
  fsType: number;
  embeddingPermission: FontEmbeddingPermission;
  noSubsetting: boolean;
  bitmapOnly: boolean;
  codePageRange1: number;
  codePageRange2: number;
}

export interface SfntCmap {
  isSymbol: boolean;
  hasUnicode: boolean;
  covers(codePoint: number): boolean;
  coversAll(sample: string): boolean;
  hasSymbolByte(byte: number): boolean;
}

export interface SfntFaceHeader {
  faceIndex: number;
  faceCount: number;
  collectionOffset: number | null;
  kind: 'ttf' | 'otf';
  families: string[];
  fullNames: string[];
  postScriptNames: string[];
  weight: number;
  italic: boolean;
  bold: boolean;
  fsType: number;
  embeddingPermission: FontEmbeddingPermission;
  isSymbol: boolean;
  hasUnicode: boolean;
}

export function isSfntTag(tag: number): boolean {
  return tag === SFNT_TRUETYPE || tag === SFNT_CFF || tag === SFNT_APPLE;
}

export function validateFontContainer(bytes: Buffer): { kind: FontContainerKind; extension: string; mimeType: string } | undefined {
  if (bytes.length < 12) return undefined;
  const tag = bytes.readUInt32BE(0);
  const magic = bytes.toString('ascii', 0, 4);
  if (magic === 'wOFF' || magic === 'wOF2') {
    const header = magic === 'wOFF' ? 44 : 48;
    if (bytes.length < header) return undefined;
    const tables = bytes.readUInt16BE(12);
    if (bytes.readUInt32BE(8) !== bytes.length || !tables || bytes.readUInt16BE(14) || !bytes.readUInt32BE(16)) return undefined;
    if (magic === 'wOFF') {
      const directoryEnd = header + tables * 20;
      if (directoryEnd > bytes.length) return undefined;
      for (let i = 0; i < tables; i++) {
        const at = header + i * 20;
        const offset = bytes.readUInt32BE(at + 4);
        const length = bytes.readUInt32BE(at + 8);
        const original = bytes.readUInt32BE(at + 12);
        if (length > original || offset + length > bytes.length || (length && offset < directoryEnd)) return undefined;
      }
      return { kind: 'woff', extension: 'woff', mimeType: 'font/woff' };
    }
    if (bytes.readUInt32BE(20) > bytes.length - header) return undefined;
    return { kind: 'woff2', extension: 'woff2', mimeType: 'font/woff2' };
  }
  if (tag === TTC_TAG) {
    const count = bytes.readUInt32BE(8);
    if (!count || count > MAX_COLLECTION_FACES || 12 + count * 4 > bytes.length) return undefined;
    for (let i = 0; i < count; i++) {
      const faceOffset = bytes.readUInt32BE(12 + i * 4);
      if (!parseSfntTableDirectory(bytes, faceOffset, bytes.length)) return undefined;
    }
    return { kind: 'ttc', extension: 'ttc', mimeType: 'font/collection' };
  }
  if (!isSfntTag(tag)) return undefined;
  const tables = bytes.readUInt16BE(4);
  const directoryEnd = 12 + tables * 16;
  if (!tables || directoryEnd > bytes.length) return undefined;
  for (let i = 0; i < tables; i++) {
    const at = 12 + i * 16;
    const offset = bytes.readUInt32BE(at + 8);
    const length = bytes.readUInt32BE(at + 12);
    if (offset + length > bytes.length || (length && offset < directoryEnd)) return undefined;
  }
  return tag === SFNT_CFF
    ? { kind: 'otf', extension: 'otf', mimeType: 'font/otf' }
    : { kind: 'ttf', extension: 'ttf', mimeType: 'font/ttf' };
}

export function parseSfntTableDirectory(data: Buffer, offset: number, fileLength = data.length): Map<number, SfntTableEntry> | undefined {
  if (offset < 0 || offset + 12 > data.length) return undefined;
  const tag = data.readUInt32BE(offset);
  if (!isSfntTag(tag)) return undefined;
  const count = data.readUInt16BE(offset + 4);
  if (!count || count > MAX_TABLES || offset + 12 + count * 16 > data.length) return undefined;
  const tables = new Map<number, SfntTableEntry>();
  for (let i = 0; i < count; i++) {
    const entry = offset + 12 + i * 16;
    const tableTag = data.readUInt32BE(entry);
    const checksum = data.readUInt32BE(entry + 4);
    const tableOffset = data.readUInt32BE(entry + 8);
    const length = data.readUInt32BE(entry + 12);
    if (tableOffset + length > fileLength) return undefined;
    tables.set(tableTag, { tag: tableTag, checksum, offset: tableOffset, length });
  }
  return tables;
}

export function sfntTableBuffers(data: Buffer, offset: number): Map<number, Buffer> {
  const dir = parseSfntTableDirectory(data, offset);
  const out = new Map<number, Buffer>();
  if (!dir) return out;
  for (const [tag, entry] of dir) {
    out.set(tag, data.subarray(entry.offset, entry.offset + entry.length));
  }
  return out;
}

export function extractTtcFace(data: Buffer, faceIndex = 0): Buffer | undefined {
  if (data.length < 12) return undefined;
  const rootTag = data.readUInt32BE(0);
  if (isSfntTag(rootTag)) return faceIndex === 0 ? data : undefined;
  if (rootTag !== TTC_TAG) return undefined;
  const count = data.readUInt32BE(8);
  if (faceIndex < 0 || faceIndex >= count || count > MAX_COLLECTION_FACES || 12 + count * 4 > data.length) return undefined;
  const sfntOffset = data.readUInt32BE(12 + faceIndex * 4);
  const dir = parseSfntTableDirectory(data, sfntOffset);
  if (!dir || !dir.size) return undefined;
  const entries = [...dir.values()].sort((a, b) => a.tag - b.tag);
  const numTables = entries.length;
  let searchRange = 16;
  let entrySelector = 0;
  while (searchRange * 2 <= numTables * 16) {
    searchRange *= 2;
    entrySelector++;
  }
  const rangeShift = numTables * 16 - searchRange;
  const headerLen = 12 + numTables * 16;
  let dataBytes = 0;
  for (const entry of entries) dataBytes += (entry.length + 3) & ~3;
  const out = Buffer.alloc(headerLen + dataBytes);
  out.writeUInt32BE(data.readUInt32BE(sfntOffset), 0);
  out.writeUInt16BE(numTables, 4);
  out.writeUInt16BE(searchRange, 6);
  out.writeUInt16BE(entrySelector, 8);
  out.writeUInt16BE(rangeShift, 10);
  let cursor = headerLen;
  for (let i = 0; i < numTables; i++) {
    const entry = entries[i]!;
    const record = 12 + i * 16;
    out.writeUInt32BE(entry.tag, record);
    out.writeUInt32BE(entry.checksum, record + 4);
    out.writeUInt32BE(cursor, record + 8);
    out.writeUInt32BE(entry.length, record + 12);
    data.copy(out, cursor, entry.offset, entry.offset + entry.length);
    cursor += (entry.length + 3) & ~3;
  }
  return out;
}

export function embeddingPermissionOf(fsType: number): FontEmbeddingPermission {
  const lower = fsType & 0x0f;
  if (lower & 0x08) return 'editable';
  if (lower & 0x04) return 'preview-and-print';
  if (lower & 0x02) return 'restricted-license';
  return 'installable';
}

export function parseOs2Info(table: Buffer | undefined): SfntOs2Info {
  if (!table || table.length < 64) {
    return { weight: 400, italic: false, bold: false, fsType: 0, embeddingPermission: 'installable', noSubsetting: false, bitmapOnly: false, codePageRange1: 0, codePageRange2: 0 };
  }
  const version = table.readUInt16BE(0);
  const weight = table.readUInt16BE(4) || 400;
  const fsType = table.readUInt16BE(8);
  const fsSelection = table.readUInt16BE(62);
  const codePageRange1 = version >= 1 && table.length >= 86 ? table.readUInt32BE(78) : 0;
  const codePageRange2 = version >= 1 && table.length >= 86 ? table.readUInt32BE(82) : 0;
  return {
    weight,
    italic: Boolean(fsSelection & 0x01),
    bold: Boolean(fsSelection & 0x20) || weight >= 700,
    fsType,
    embeddingPermission: embeddingPermissionOf(fsType),
    noSubsetting: Boolean(fsType & 0x0100),
    bitmapOnly: Boolean(fsType & 0x0200),
    codePageRange1,
    codePageRange2,
  };
}

export function parseSfntNames(table: Buffer | undefined): SfntNameSet {
  const families = new Set<string>();
  const fullNames = new Set<string>();
  const postScriptNames = new Set<string>();
  if (!table || table.length < 6) return { families: [], fullNames: [], postScriptNames: [] };
  const count = table.readUInt16BE(2);
  const stringOffset = table.readUInt16BE(4);
  for (let i = 0; i < count; i++) {
    const entry = 6 + i * 12;
    if (entry + 12 > table.length) break;
    const platform = table.readUInt16BE(entry);
    const encoding = table.readUInt16BE(entry + 2);
    const nameId = table.readUInt16BE(entry + 6);
    if (nameId !== 1 && nameId !== 4 && nameId !== 6 && nameId !== 16) continue;
    const length = table.readUInt16BE(entry + 8);
    const start = stringOffset + table.readUInt16BE(entry + 10);
    if (!length || start + length > table.length) continue;
    let decoded = '';
    if (platform === 0 || platform === 3) {
      if (length % 2 !== 0) continue;
      decoded = Buffer.from(table.subarray(start, start + length)).swap16().toString('utf16le');
    } else if (platform === 1 && encoding === 0) {
      decoded = table.subarray(start, start + length).toString('latin1');
    } else continue;
    const trimmed = decoded.replace(/\0/g, '').trim();
    if (!trimmed) continue;
    if (nameId === 1 || nameId === 16) families.add(trimmed);
    else if (nameId === 4) fullNames.add(trimmed);
    else if (nameId === 6) postScriptNames.add(trimmed);
  }
  return { families: [...families], fullNames: [...fullNames], postScriptNames: [...postScriptNames] };
}

function cmapFormat4Lookup(subtable: Buffer, code: number): number {
  if (subtable.length < 16 || code < 0 || code > 0xffff) return 0;
  const segments = subtable.readUInt16BE(6) / 2;
  if (!Number.isInteger(segments) || 16 + 8 * segments > subtable.length) return 0;
  let low = 0;
  let high = segments - 1;
  while (low <= high) {
    const mid = (low + high) >> 1;
    const end = subtable.readUInt16BE(14 + mid * 2);
    if (code > end) { low = mid + 1; continue; }
    const start = subtable.readUInt16BE(16 + (segments + mid) * 2);
    if (code < start) { high = mid - 1; continue; }
    const delta = subtable.readInt16BE(16 + (segments * 2 + mid) * 2);
    const rangePos = 16 + (segments * 3 + mid) * 2;
    const rangeOffset = subtable.readUInt16BE(rangePos);
    if (!rangeOffset) return (code + delta) & 0xffff;
    const glyphPos = rangePos + rangeOffset + (code - start) * 2;
    if (glyphPos + 2 > subtable.length) return 0;
    const glyph = subtable.readUInt16BE(glyphPos);
    return glyph ? (glyph + delta) & 0xffff : 0;
  }
  return 0;
}

function cmapFormat12Lookup(subtable: Buffer, code: number): number {
  if (subtable.length < 16 || code < 0) return 0;
  const groups = subtable.readUInt32BE(12);
  if (16 + groups * 12 > subtable.length) return 0;
  let low = 0;
  let high = groups - 1;
  while (low <= high) {
    const mid = (low + high) >> 1;
    const group = 16 + mid * 12;
    const start = subtable.readUInt32BE(group);
    const end = subtable.readUInt32BE(group + 4);
    if (code < start) high = mid - 1;
    else if (code > end) low = mid + 1;
    else return subtable.readUInt32BE(group + 8) + code - start;
  }
  return 0;
}

export function parseCmap(table: Buffer | undefined): SfntCmap {
  const unicodeSubtables: { format: 4 | 12; data: Buffer }[] = [];
  const symbolSubtables: Buffer[] = [];
  if (table && table.length >= 4) {
    const count = table.readUInt16BE(2);
    for (let i = 0; i < count; i++) {
      const entry = 4 + i * 8;
      if (entry + 8 > table.length) break;
      const platform = table.readUInt16BE(entry);
      const encoding = table.readUInt16BE(entry + 2);
      const start = table.readUInt32BE(entry + 4);
      if (start + 8 > table.length) continue;
      const format = table.readUInt16BE(start);
      if (format !== 4 && format !== 12) continue;
      const length = format === 4 ? table.readUInt16BE(start + 2) : table.readUInt32BE(start + 4);
      if (!length || start + length > table.length) continue;
      const sub = table.subarray(start, start + length);
      if (platform === 3 && encoding === 0 && format === 4) {
        symbolSubtables.push(sub);
      } else if (platform === 0 || (platform === 3 && (encoding === 1 || encoding === 10))) {
        unicodeSubtables.push({ format, data: sub });
      }
    }
  }
  unicodeSubtables.sort((a, b) => b.format - a.format);
  const covers = (codePoint: number): boolean => {
    for (const sub of unicodeSubtables) {
      const gid = sub.format === 12 ? cmapFormat12Lookup(sub.data, codePoint) : cmapFormat4Lookup(sub.data, codePoint);
      if (gid !== 0) return true;
    }
    return false;
  };
  const hasSymbolByte = (byte: number): boolean => {
    if (byte < 0 || byte > 0xff) return false;
    for (const sub of symbolSubtables) {
      if (cmapFormat4Lookup(sub, 0xf000 + byte) !== 0 || cmapFormat4Lookup(sub, byte) !== 0) return true;
    }
    return false;
  };
  return {
    isSymbol: symbolSubtables.length > 0,
    hasUnicode: unicodeSubtables.length > 0,
    covers,
    coversAll(sample: string): boolean {
      for (const ch of sample) if (!covers(ch.codePointAt(0)!)) return false;
      return true;
    },
    hasSymbolByte,
  };
}

export function inspectFontBuffer(data: Buffer): SfntFaceHeader[] {
  if (data.length < 12) return [];
  const rootTag = data.readUInt32BE(0);
  const collection = rootTag === TTC_TAG;
  if (!collection && !isSfntTag(rootTag)) return [];
  const count = collection ? data.readUInt32BE(8) : 1;
  if (!count || count > MAX_COLLECTION_FACES || (collection && 12 + count * 4 > data.length)) return [];
  const faces: SfntFaceHeader[] = [];
  for (let faceIndex = 0; faceIndex < count; faceIndex++) {
    const offset = collection ? data.readUInt32BE(12 + faceIndex * 4) : 0;
    const tables = sfntTableBuffers(data, offset);
    if (!tables.size) continue;
    const names = parseSfntNames(tables.get(TAG_NAME));
    const os2 = parseOs2Info(tables.get(TAG_OS2));
    const cmap = parseCmap(tables.get(TAG_CMAP));
    const sfntTag = data.readUInt32BE(offset);
    faces.push({
      faceIndex,
      faceCount: count,
      collectionOffset: collection ? offset : null,
      kind: sfntTag === SFNT_CFF ? 'otf' : 'ttf',
      ...names,
      weight: os2.weight,
      italic: os2.italic,
      bold: os2.bold,
      fsType: os2.fsType,
      embeddingPermission: os2.embeddingPermission,
      isSymbol: cmap.isSymbol,
      hasUnicode: cmap.hasUnicode,
    });
  }
  return faces;
}

async function readRange(handle: Awaited<ReturnType<typeof open>>, offset: number, length: number): Promise<Buffer | undefined> {
  if (offset < 0 || length <= 0 || length > MAX_METADATA_TABLE_BYTES) return undefined;
  const buf = Buffer.allocUnsafe(length);
  let total = 0;
  while (total < length) {
    const { bytesRead } = await handle.read(buf, total, length - total, offset + total);
    if (!bytesRead) return undefined;
    total += bytesRead;
  }
  return buf;
}

export async function readFontFileMetadata(path: string, maxFileBytes = 64 * 1024 ** 2): Promise<SfntFaceHeader[]> {
  let handle: Awaited<ReturnType<typeof open>> | undefined;
  try {
    handle = await open(path, 'r');
    const info = await handle.stat();
    if (!info.isFile() || info.size < 12 || info.size > maxFileBytes) return [];
    const probeLen = Math.min(info.size, 4096);
    const head = await readRange(handle, 0, probeLen);
    if (!head) return [];
    const rootTag = head.readUInt32BE(0);
    const collection = rootTag === TTC_TAG;
    if (!collection && !isSfntTag(rootTag)) return [];
    const count = collection ? head.readUInt32BE(8) : 1;
    if (!count || count > MAX_COLLECTION_FACES) return [];
    const offsetsEnd = collection ? 12 + count * 4 : 0;
    const ttcHead = collection && offsetsEnd > head.length ? await readRange(handle, 0, offsetsEnd) : head;
    if (!ttcHead || (collection && offsetsEnd > ttcHead.length)) return [];
    const faces: SfntFaceHeader[] = [];
    for (let faceIndex = 0; faceIndex < count; faceIndex++) {
      const sfntOffset = collection ? ttcHead.readUInt32BE(12 + faceIndex * 4) : 0;
      if (sfntOffset + 12 > info.size) continue;
      const sfntHead = sfntOffset + 12 <= head.length
        ? head.subarray(sfntOffset, sfntOffset + 12)
        : await readRange(handle, sfntOffset, 12);
      if (!sfntHead) continue;
      const sfntTag = sfntHead.readUInt32BE(0);
      if (!isSfntTag(sfntTag)) continue;
      const tableCount = sfntHead.readUInt16BE(4);
      if (!tableCount || tableCount > MAX_TABLES) continue;
      const dirLen = 12 + tableCount * 16;
      if (sfntOffset + dirLen > info.size) continue;
      const dirBuf = sfntOffset + dirLen <= head.length
        ? head.subarray(sfntOffset, sfntOffset + dirLen)
        : await readRange(handle, sfntOffset, dirLen);
      if (!dirBuf) continue;
      const dir = parseSfntTableDirectory(dirBuf, 0, info.size);
      if (!dir) continue;
      const readTable = async (tag: number) => {
        const entry = dir.get(tag);
        if (!entry || entry.length > MAX_METADATA_TABLE_BYTES) return undefined;
        return entry.offset + entry.length <= head.length
          ? head.subarray(entry.offset, entry.offset + entry.length)
          : readRange(handle!, entry.offset, entry.length);
      };
      const [nameBuf, os2Buf, cmapHead] = await Promise.all([
        readTable(TAG_NAME),
        readTable(TAG_OS2),
        (async () => {
          const entry = dir.get(TAG_CMAP);
          if (!entry || entry.length < 4) return undefined;
          const headerLen = Math.min(entry.length, 256);
          return entry.offset + headerLen <= head.length
            ? head.subarray(entry.offset, entry.offset + headerLen)
            : readRange(handle!, entry.offset, headerLen);
        })(),
      ]);
      const names = parseSfntNames(nameBuf);
      const os2 = parseOs2Info(os2Buf);
      let isSymbol = false;
      let hasUnicode = false;
      if (cmapHead && cmapHead.length >= 4) {
        const subCount = Math.min(cmapHead.readUInt16BE(2), Math.floor((cmapHead.length - 4) / 8));
        for (let i = 0; i < subCount; i++) {
          const p = cmapHead.readUInt16BE(4 + i * 8);
          const e = cmapHead.readUInt16BE(6 + i * 8);
          if (p === 3 && e === 0) isSymbol = true;
          else if (p === 0 || (p === 3 && (e === 1 || e === 10))) hasUnicode = true;
        }
      }
      faces.push({
        faceIndex,
        faceCount: count,
        collectionOffset: collection ? sfntOffset : null,
        kind: sfntTag === SFNT_CFF ? 'otf' : 'ttf',
        ...names,
        weight: os2.weight,
        italic: os2.italic,
        bold: os2.bold,
        fsType: os2.fsType,
        embeddingPermission: os2.embeddingPermission,
        isSymbol,
        hasUnicode,
      });
    }
    return faces;
  } catch {
    return [];
  } finally {
    await handle?.close().catch(() => undefined);
  }
}

export async function readFontCmap(path: string, faceIndex = 0, maxFileBytes = 64 * 1024 ** 2): Promise<SfntCmap | undefined> {
  let handle: Awaited<ReturnType<typeof open>> | undefined;
  try {
    handle = await open(path, 'r');
    const info = await handle.stat();
    if (!info.isFile() || info.size < 12 || info.size > maxFileBytes) return undefined;
    const head = await readRange(handle, 0, Math.min(info.size, 4096));
    if (!head) return undefined;
    const rootTag = head.readUInt32BE(0);
    const collection = rootTag === TTC_TAG;
    if (!collection && !isSfntTag(rootTag)) return undefined;
    const count = collection ? head.readUInt32BE(8) : 1;
    if (faceIndex < 0 || faceIndex >= count || count > MAX_COLLECTION_FACES) return undefined;
    const ttcHead = collection && 12 + count * 4 > head.length ? await readRange(handle, 0, 12 + count * 4) : head;
    if (!ttcHead) return undefined;
    const sfntOffset = collection ? ttcHead.readUInt32BE(12 + faceIndex * 4) : 0;
    const sfntHead = await readRange(handle, sfntOffset, 12);
    if (!sfntHead) return undefined;
    const tableCount = sfntHead.readUInt16BE(4);
    if (!tableCount || tableCount > MAX_TABLES) return undefined;
    const dirBuf = await readRange(handle, sfntOffset, 12 + tableCount * 16);
    if (!dirBuf) return undefined;
    const dir = parseSfntTableDirectory(dirBuf, 0, info.size);
    const cmapEntry = dir?.get(TAG_CMAP);
    if (!cmapEntry || cmapEntry.length > 8 * 1024 * 1024) return undefined;
    const cmapBuf = Buffer.allocUnsafe(cmapEntry.length);
    let total = 0;
    while (total < cmapEntry.length) {
      const { bytesRead } = await handle.read(cmapBuf, total, cmapEntry.length - total, cmapEntry.offset + total);
      if (!bytesRead) return undefined;
      total += bytesRead;
    }
    return parseCmap(cmapBuf);
  } catch {
    return undefined;
  } finally {
    await handle?.close().catch(() => undefined);
  }
}
