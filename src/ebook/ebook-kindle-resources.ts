import { createHash } from 'node:crypto';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { inflateSync } from 'node:zlib';
import { DEFAULT_CONFIG, positiveConfigValue } from '../config.js';
import { DocumentError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';

export interface KindleFontResource {
  href: string; path: string; mimeType: string; sourceSha256: string; sourceBytes: number; decodedSha256: string;
}
export interface KindleFontResult {
  resources: KindleFontResource[];
  files: { path: string; sha256: string; bytes: number; mimeType: string }[];
  bytes: number;
  issues: { source: string; code: string; message: string }[];
}
type FontConfig = Pick<DocumentConfig, 'maxArchiveEntries' | 'maxImageBytes' | 'maxArtifactBytes'>;
const hash = (value: Uint8Array) => createHash('sha256').update(value).digest('hex');
function corrupt(message: string): never { throw new DocumentError('DOCUMENT_CORRUPT', message, { backend: 'node-ebook-kindle-resources' }); }

export function inspectKindleResourceRecords(bytes: Buffer, maxEntries: number) {
  if (bytes.length < 86 || bytes.toString('ascii', 60, 68) !== 'BOOKMOBI') corrupt('Invalid Kindle resource container.');
  const count = bytes.readUInt16BE(76), tableEnd = 78 + count * 8;
  if (!count || count > maxEntries || tableEnd > bytes.length) corrupt('Invalid Kindle resource record count.');
  const offsets: number[] = []; let previous = tableEnd - 1;
  for (let i = 0; i < count; i++) {
    const at = bytes.readUInt32BE(78 + i * 8);
    if (at <= previous || at >= bytes.length) corrupt('Invalid Kindle resource record offsets.');
    offsets.push(at); previous = at;
  }
  const first = offsets[0]!, firstEnd = offsets[1] ?? bytes.length;
  if (first + 112 > firstEnd || bytes.toString('ascii', first + 16, first + 20) !== 'MOBI') corrupt('Invalid Kindle resource header.');
  const start = bytes.readUInt32BE(first + 108);
  return { start, locate(number: number) {
    const index = start + number - 1;
    if (!Number.isSafeInteger(number) || number < 1 || start === 0xffffffff || !Number.isSafeInteger(index) || index >= count) return undefined;
    const offset = offsets[index]!, length = (offsets[index + 1] ?? bytes.length) - offset;
    return { offset, length };
  } };
}

export function kindleResourceRecord(bytes: Buffer, reference: string, maxBytes: number, maxEntries = 20_000): Buffer {
  const match = /^kindle:embed:([0-9a-v]+)(?:\?[^#]*)?$/i.exec(reference);
  if (!match) corrupt('Invalid Kindle embedded resource reference.');
  const range = inspectKindleResourceRecords(bytes, maxEntries).locate(Number.parseInt(match[1]!, 32));
  if (!range) corrupt('Kindle resource references a missing record.');
  if (range.length > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Kindle resource exceeds its byte budget.');
  return bytes.subarray(range.offset, range.offset + range.length);
}

function fontType(bytes: Buffer): { extension: string; mimeType: string } {
  if (bytes.length < 12) corrupt('Truncated Kindle font data.');
  const magic = bytes.toString('ascii', 0, 4);
  if (magic === 'wOFF' || magic === 'wOF2') {
    const header = magic === 'wOFF' ? 44 : 48;
    if (bytes.length < header || bytes.readUInt32BE(8) !== bytes.length || !bytes.readUInt16BE(12)) corrupt('Invalid Kindle WOFF font header.');
    return { extension: magic === 'wOFF' ? 'woff' : 'woff2', mimeType: magic === 'wOFF' ? 'font/woff' : 'font/woff2' };
  }
  if (bytes.readUInt32BE(0) !== 0x00010000 && !['OTTO', 'true'].includes(magic)) corrupt('Unrecognized Kindle font data.');
  const tables = bytes.readUInt16BE(4), directoryEnd = 12 + tables * 16;
  if (!tables || directoryEnd > bytes.length) corrupt('Invalid Kindle font table directory.');
  for (let i = 0; i < tables; i++) {
    const at = 12 + i * 16, offset = bytes.readUInt32BE(at + 8), length = bytes.readUInt32BE(at + 12);
    if (offset < directoryEnd || offset + length > bytes.length) corrupt('Kindle font table exceeds decoded data.');
  }
  return { extension: magic === 'OTTO' ? 'otf' : 'ttf', mimeType: magic === 'OTTO' ? 'font/otf' : 'font/ttf' };
}

export function decodeKindleFont(record: Buffer, maxBytes: number): { bytes: Buffer; extension: string; mimeType: string } {
  if (record.length < 24 || record.toString('ascii', 0, 4) !== 'FONT') corrupt('Kindle resource is not a FONT record.');
  const declared = record.readUInt32BE(4), flags = record.readUInt32BE(8), dataStart = record.readUInt32BE(12), keyLength = record.readUInt32BE(16), keyStart = record.readUInt32BE(20);
  if (!declared || declared > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Kindle font expanded size exceeds its byte budget.');
  if (flags & ~3 || dataStart < 24 || dataStart >= record.length) corrupt('Invalid Kindle FONT flags or data bounds.');
  let data = Buffer.from(record.subarray(dataStart));
  if (flags & 2) {
    if (!keyLength || keyLength > 4096 || keyStart < 24 || keyStart + keyLength > dataStart) corrupt('Invalid Kindle FONT XOR key bounds.');
    const key = record.subarray(keyStart, keyStart + keyLength), length = Math.min(keyLength === 16 ? 1024 : 1040, data.length);
    for (let i = 0; i < length; i++) data[i] = data[i]! ^ key[i % key.length]!;
  }
  if (flags & 1) {
    try { data = inflateSync(data, { maxOutputLength: Math.min(declared, maxBytes) }); }
    catch { corrupt('Invalid or oversized compressed Kindle font stream.'); }
  }
  if (data.length !== declared) corrupt('Kindle FONT decoded length differs from its declared size.');
  return { bytes: data, ...fontType(data) };
}

export async function extractKindleFontResources(bytes: Buffer, assetDir: string, references: string[], config: FontConfig): Promise<KindleFontResult> {
  const result: KindleFontResult = { resources: [], files: [], bytes: 0, issues: [] }, saved = new Set<string>();
  const maxBytes = positiveConfigValue(config.maxImageBytes, DEFAULT_CONFIG.maxImageBytes);
  const maxTotal = positiveConfigValue(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes);
  const maxEntries = positiveConfigValue(config.maxArchiveEntries, DEFAULT_CONFIG.maxArchiveEntries);
  if (references.length > maxEntries) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Kindle font reference count exceeds its budget.');
  await mkdir(assetDir, { recursive: true, mode: 0o700 });
  for (const reference of new Set(references)) {
    try {
      const raw = kindleResourceRecord(bytes, reference, maxBytes, maxEntries);
      if (raw.toString('ascii', 0, 4) !== 'FONT') continue;
      const font = decodeKindleFont(raw, maxBytes), sha256 = hash(font.bytes), path = `${sha256}.original.${font.extension}`;
      if (!saved.has(path)) {
        if (result.bytes + font.bytes.length > maxTotal) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Kindle font artifacts exceed their byte budget.');
        await writeFile(join(assetDir, path), font.bytes, { mode: 0o600, flag: 'wx' });
        saved.add(path); result.bytes += font.bytes.length;
        result.files.push({ path, sha256, bytes: font.bytes.length, mimeType: font.mimeType });
      }
      result.resources.push({ href: reference, path, mimeType: font.mimeType, sourceSha256: hash(raw), sourceBytes: raw.length, decodedSha256: sha256 });
    } catch (error) {
      if (error instanceof DocumentError && error.code === 'DOCUMENT_TOO_LARGE') throw error;
      result.issues.push({ source: reference, code: error instanceof DocumentError ? error.code : 'EBOOK_FONT_EXTRACTION_FAILED', message: error instanceof Error ? error.message : 'Kindle font extraction failed.' });
    }
  }
  return result;
}
