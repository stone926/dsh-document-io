import type { DocumentConfig } from './service-types.js';
import { DocumentError } from './errors.js';
import iconv from 'iconv-lite';
import type { EbookFormat } from './document-formats.js';
function fail(message: string): never { throw new DocumentError('DOCUMENT_CORRUPT', message, { backend: 'node-ebook' }); }
function budget(message: string): never { throw new DocumentError('DOCUMENT_TOO_LARGE', message, { backend: 'node-ebook' }); }
function bounded(value: number | undefined, fallback: number, ceiling: number) { return Number.isSafeInteger(value) && value! > 0 ? Math.min(value!, ceiling) : fallback; }
export interface ZipEntry { name: string; aliases?: string[]; size: number; crc: number; dataOffset: number; compressedSize: number; method: 0 | 8 }
function validName(name: string) {
  return !!name && !/[\\\u0000-\u001f\u007f]/u.test(name) && !name.startsWith('/') && !name.includes('//') && !/^[a-z]:/i.test(name)
    && !name.split('/').some(part => part === '..' || part === '.');
}
function utf8Name(bytes: Uint8Array) {
  try { return new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes); }
  catch { return fail('Invalid UTF-8 EPUB ZIP entry name.'); }
}
function nameCrc32(bytes: Uint8Array) {
  let value = 0xffffffff;
  for (const byte of bytes) {
    value ^= byte;
    for (let bit = 0; bit < 8; bit++) value = value & 1 ? 0xedb88320 ^ value >>> 1 : value >>> 1;
  }
  return (value ^ 0xffffffff) >>> 0;
}
function zipNames(raw: Buffer, flags: number, extra: Buffer) {
  let unicodePath: string | undefined;
  for (let offset = 0; offset < extra.length;) {
    if (offset + 4 > extra.length) fail('Truncated EPUB ZIP extra field.');
    const kind = extra.readUInt16LE(offset), length = extra.readUInt16LE(offset + 2), end = offset + 4 + length;
    if (end > extra.length) fail('Truncated EPUB ZIP extra field.');
    if (kind === 0x7075 && length >= 5 && extra[offset + 4] === 1 && extra.readUInt32LE(offset + 5) === nameCrc32(raw)) {
      const decoded = utf8Name(extra.subarray(offset + 9, end));
      if (unicodePath !== undefined && unicodePath !== decoded) fail('Conflicting EPUB ZIP Unicode path fields.');
      unicodePath = decoded;
    }
    offset = end;
  }
  if (flags & 0x800) {
    const name = utf8Name(raw);
    if (unicodePath !== undefined && unicodePath !== name) fail('Conflicting EPUB ZIP UTF-8 and Unicode path names.');
    if (!validName(name)) fail('Unsafe EPUB ZIP entry name.');
    return { name, aliases: [] };
  }
  const standard = iconv.decode(raw, 'cp437'), name = unicodePath ?? standard;
  if (!validName(name) || !validName(standard)) fail('Unsafe EPUB ZIP entry name.');
  const aliases = new Set<string>();
  if (standard !== name) aliases.add(standard);
  if (unicodePath === undefined) {
    for (const encoding of ['utf-8', 'gb18030']) {
      const candidate = iconv.decode(raw, encoding);
      if (candidate !== name && !candidate.includes('\ufffd') && validName(candidate) && iconv.encode(candidate, encoding).equals(raw)) aliases.add(candidate);
    }
  }
  return { name, aliases: [...aliases] };
}
export function inspectEbookZip(bytes: Buffer, config: Pick<DocumentConfig, "maxArchiveEntries" | "maxUncompressedBytes">): ZipEntry[] {
  const lim = { entries: bounded(config.maxArchiveEntries, 20_000, 100_000), expanded: bounded(config.maxUncompressedBytes, 256 << 20, 512 << 20) };
  let end = -1;
  for (let offset = bytes.length - 22; offset >= Math.max(0, bytes.length - 65_557); offset--) {
    if (bytes.readUInt32LE(offset) === 0x06054b50 && offset + 22 + bytes.readUInt16LE(offset + 20) === bytes.length) { end = offset; break; }
  }
  if (end < 0) fail('EPUB ZIP end record is missing or truncated.');
  const count = bytes.readUInt16LE(end + 10), size = bytes.readUInt32LE(end + 12), start = bytes.readUInt32LE(end + 16);
  if (bytes.readUInt16LE(end + 4) || bytes.readUInt16LE(end + 6) || bytes.readUInt16LE(end + 8) !== count || count === 0xffff || start === 0xffffffff || size === 0xffffffff) fail('Multipart and ZIP64 EPUB archives are unsupported.');
  if (count > lim.entries) budget('EPUB ZIP entry count exceeds its budget.');
  if (start + size !== end) fail('Invalid EPUB ZIP central directory.');
  const entries: ZipEntry[] = [], names = new Set<string>(); let offset = start, total = 0;
  for (let i = 0; i < count; i++) {
    if (offset + 46 > end || bytes.readUInt32LE(offset) !== 0x02014b50) fail('Truncated EPUB ZIP entry.');
    const flags = bytes.readUInt16LE(offset + 8), method = bytes.readUInt16LE(offset + 10), compressed = bytes.readUInt32LE(offset + 20), expanded = bytes.readUInt32LE(offset + 24);
    const nameLength = bytes.readUInt16LE(offset + 28), extraLength = bytes.readUInt16LE(offset + 30), commentLength = bytes.readUInt16LE(offset + 32), fileOffset = bytes.readUInt32LE(offset + 42);
    const next = offset + 46 + nameLength + extraLength + commentLength;
    if (next > end || fileOffset + 30 > start || bytes.readUInt32LE(fileOffset) !== 0x04034b50) fail('Invalid EPUB ZIP local entry.');
    if (flags & 1) throw new DocumentError('DOCUMENT_ENCRYPTED', 'Encrypted EPUB ZIP entries are unsupported.');
    if (method !== 0 && method !== 8 || expanded === 0xffffffff || compressed === 0xffffffff) fail('Unsupported EPUB ZIP compression.');
    const rawName = bytes.subarray(offset + 46, offset + 46 + nameLength);
    const { name, aliases } = zipNames(rawName, flags, bytes.subarray(offset + 46 + nameLength, offset + 46 + nameLength + extraLength));
    if (names.has(name)) fail('Unsafe or duplicate EPUB ZIP entry name.');
    const localLength = bytes.readUInt16LE(fileOffset + 26), localExtra = bytes.readUInt16LE(fileOffset + 28);
    if (!bytes.subarray(fileOffset + 30, fileOffset + 30 + localLength).equals(rawName) || fileOffset + 30 + localLength + localExtra + compressed > start || bytes.readUInt16LE(fileOffset + 8) !== method || bytes.readUInt16LE(fileOffset + 6) !== flags) fail('Inconsistent EPUB ZIP local entry.');
    names.add(name); total += expanded;
    if (total > lim.expanded) budget('EPUB expanded archive exceeds its byte budget.');
    entries.push({ name, aliases, size: expanded, crc: bytes.readUInt32LE(offset + 16), dataOffset: fileOffset + 30 + localLength + localExtra, compressedSize: compressed, method }); offset = next;
  }
  if (offset !== end) fail('EPUB ZIP entry count is inconsistent.');
  const resolvedNames = new Map<string, ZipEntry>();
  for (const entry of entries) for (const candidate of [entry.name, ...(entry.aliases ?? [])]) {
    const prior = resolvedNames.get(candidate);
    if (prior && prior !== entry) fail('Ambiguous EPUB ZIP entry name or encoding alias.');
    resolvedNames.set(candidate, entry);
  }
  return entries;
}
export function detectEbookFormat(bytes: Buffer, config: DocumentConfig): EbookFormat | undefined {
  if (bytes.length >= 78 && bytes.subarray(60, 68).toString('ascii') === 'BOOKMOBI') {
    const count = bytes.readUInt16BE(76); if (!count || bytes.length < 78 + count * 8) fail('Truncated MOBI record table.');
    const first = bytes.readUInt32BE(78);
    if (first + 40 > bytes.length || bytes.subarray(first + 16, first + 20).toString('ascii') !== 'MOBI') fail('Invalid MOBI header.');
    return bytes.readUInt32BE(first + 36) >= 8 ? 'azw3' : 'mobi';
  }
  if (bytes.length >= 4 && bytes.readUInt32LE(0) === 0x04034b50) {
    for (let end = bytes.length - 22; end >= Math.max(0, bytes.length - 65_557); end--) {
      if (bytes.readUInt32LE(end) !== 0x06054b50 || end + 22 + bytes.readUInt16LE(end + 20) !== bytes.length) continue;
      const count = bytes.readUInt16LE(end + 10), start = bytes.readUInt32LE(end + 16);
      if (count === 0xffff || start === 0xffffffff || start > end) return undefined;
      let offset = start;
      for (let i = 0; i < count; i++) {
        if (offset + 46 > end || bytes.readUInt32LE(offset) !== 0x02014b50) return undefined;
        const nameLength = bytes.readUInt16LE(offset + 28), next = offset + 46 + nameLength + bytes.readUInt16LE(offset + 30) + bytes.readUInt16LE(offset + 32);
        if (next > end) return undefined;
        if (bytes.subarray(offset + 46, offset + 46 + nameLength).toString('utf8') === 'META-INF/container.xml') return 'epub';
        offset = next;
      }
      return undefined;
    }
  }
  return undefined;
}
