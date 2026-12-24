import { setImmediate as yieldLoop } from 'node:timers/promises';
import { crc32, deflateRaw, inflateRawSync } from 'node:zlib';
import { promisify } from 'node:util';
import iconv from 'iconv-lite';
import { DEFAULT_CONFIG } from '../config.js';
import { aborted, DocumentError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';
import { workbookFailures } from './xlsx-budget.js';
import type { XmlFailures } from '../xml-types.js';
import { zipMemberChunks } from '../zip-inflate.js';

const LOCAL_SIGNATURE = 0x04034b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const END_SIGNATURE = 0x06054b50;
const DESCRIPTOR_SIGNATURE = 0x08074b50;
const ZIP64_VERSION = 45;
const U32_MAX = 0xffffffff;
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const compressMember = promisify(deflateRaw);

export interface ZipFailures extends XmlFailures {
  encrypted(message: string): never;
}

interface Entry {
  name: string;
  size: number;
  crc: number;
  flags: number;
  method: number;
  compressedSize: number;
  localOffset: number;
  centralOffset: number;
  centralEnd: number;
  rawName: Buffer;
}

function entryName(raw: Buffer, flags: number, failures: ZipFailures): string {
  if (!raw.some(byte => byte >= 128)) return raw.toString('ascii');
  try { return flags & 0x800 ? utf8.decode(raw) : iconv.decode(raw, 'cp437'); }
  catch { return failures.corrupt('Office ZIP entry name is not valid UTF-8.'); }
}

function checkName(name: string, failures: ZipFailures) {
  if (!name || name.startsWith('/') || name.includes('//') || /[\\:\u0000-\u001f\u007f]/u.test(name)
    || name.split('/').some(segment => segment === '.' || segment === '..')) {
    failures.corrupt('Office ZIP contains an invalid member name.');
  }
}

export function hasZipSignature(bytes: Buffer) {
  return bytes.length >= 4 && bytes.readUInt32LE(0) === LOCAL_SIGNATURE;
}

function zipEnd(bytes: Buffer, failures: ZipFailures = workbookFailures): number {
  // Some Office writers and block-aligned storage wrappers pad trailing zeros
  // after the declared archive comment (e.g. 16-byte AES or 512-byte sector
  // boundaries). Only an all-zero suffix whose central directory still ends
  // exactly at EOCD is accepted.
  const paddingLimit = 512;
  let padded: number | undefined;
  for (let at = bytes.length - 22; at >= Math.max(0, bytes.length - 65_557 - paddingLimit); at--) {
    if (bytes.readUInt32LE(at) !== END_SIGNATURE) continue;
    const end = at + 22 + bytes.readUInt16LE(at + 20);
    if (end === bytes.length) return at;
    if (end > bytes.length || bytes.length - end > paddingLimit || bytes.subarray(end).some(n => n !== 0)) continue;
    if (at !== bytes.readUInt32LE(at + 16) + bytes.readUInt32LE(at + 12)) continue;
    if (padded !== undefined) return failures.corrupt('Office ZIP has ambiguous padded end records.');
    padded = at;
  }
  if (padded !== undefined) return padded;
  return failures.corrupt('Office ZIP is missing its end record.');
}

function asciiFold(value: string): string {
  return value.replace(/[A-Z]/g, letter => letter.toLowerCase());
}

function validMemberAlias(value: string): boolean {
  return Boolean(value) && !value.startsWith('/') && !value.includes('//') && !/[\\:\u0000-\u001f\u007f]/u.test(value)
    && !value.split('/').some(segment => segment === '.' || segment === '..');
}

function equivalentNames(name: string, raw?: Buffer, flags = 0): string[] {
  const aliases = new Set<string>([asciiFold(name)]);
  try {
    if (!/%(?:2f|5c)/i.test(name)) {
      const decoded = asciiFold(decodeURIComponent(name));
      if (validMemberAlias(decoded)) aliases.add(decoded);
    }
  } catch {}
  if (raw && !(flags & 0x800) && raw.some(byte => byte >= 128)) {
    for (const encoding of ['utf-8', 'gb18030']) {
      const candidate = iconv.decode(raw, encoding);
      if (candidate !== name && !candidate.includes('�') && validMemberAlias(candidate)
        && iconv.encode(candidate, encoding).equals(raw)) {
        aliases.add(asciiFold(candidate));
      }
    }
  }
  return [...aliases];
}

function localZip64Sizes(bytes: Buffer, extraStart: number, extraEnd: number, size: number, compressed: number, failures: ZipFailures) {
  if (size !== U32_MAX && compressed !== U32_MAX) return { size, compressed };
  for (let at = extraStart; at + 4 <= extraEnd;) {
    const field = bytes.readUInt16LE(at), length = bytes.readUInt16LE(at + 2), end = at + 4 + length;
    if (end > extraEnd) break;
    if (field === 1) {
      let cursor = at + 4;
      const read = () => {
        if (cursor + 8 > end) return failures.corrupt('Office ZIP is missing local ZIP64 sizes.');
        const value = bytes.readBigUInt64LE(cursor);
        if (value > BigInt(U32_MAX)) return failures.corrupt('Office ZIP local size disagrees with its directory.');
        cursor += 8;
        return Number(value);
      };
      return { size: size === U32_MAX ? read() : size, compressed: compressed === U32_MAX ? read() : compressed };
    }
    at = end;
  }
  return failures.corrupt('Office ZIP is missing local ZIP64 sizes.');
}

function localMember(bytes: Buffer, entry: Entry, centralStart: number, failures: ZipFailures) {
  const at = entry.localOffset;
  if (at + 30 > centralStart || bytes.readUInt32LE(at) !== LOCAL_SIGNATURE
    || bytes.readUInt16LE(at + 6) !== entry.flags || bytes.readUInt16LE(at + 8) !== entry.method) {
    return failures.corrupt('Office ZIP local entry disagrees with the central directory.');
  }
  const extraAt = at + 30 + bytes.readUInt16LE(at + 26), dataAt = extraAt + bytes.readUInt16LE(at + 28);
  const end = dataAt + entry.compressedSize;
  if (end > centralStart || !bytes.subarray(at + 30, extraAt).equals(entry.rawName)) {
    return failures.corrupt('Office ZIP local entry has an invalid name or byte span.');
  }
  const crc = bytes.readUInt32LE(at + 14);
  const packed32 = bytes.readUInt32LE(at + 18), size32 = bytes.readUInt32LE(at + 22);
  const { size, compressed } = localZip64Sizes(bytes, extraAt, dataAt, size32, packed32, failures);
  if (!(entry.flags & 0x08)) {
    if (crc !== entry.crc || compressed !== entry.compressedSize || size !== entry.size) {
      return failures.corrupt('Office ZIP local entry has inconsistent checksum or sizes.');
    }
    return { dataAt, end };
  }
  if ((crc && crc !== entry.crc) || (compressed && compressed !== entry.compressedSize) || (size && size !== entry.size)) {
    return failures.corrupt('Office ZIP local entry has inconsistent checksum or sizes.');
  }
  const hasZip64Sizes = packed32 === U32_MAX || size32 === U32_MAX;
  const widths = hasZip64Sizes ? [20] : bytes.readUInt16LE(at + 4) >= ZIP64_VERSION ? [20, 12] : [12];
  for (const start of [end, end + 4]) {
    if (start + 4 > centralStart || (start !== end && bytes.readUInt32LE(end) !== DESCRIPTOR_SIGNATURE)) continue;
    if (bytes.readUInt32LE(start) !== entry.crc) continue;
    for (const width of widths) {
      if (start + width > centralStart) continue;
      const correct = width === 20
        ? bytes.readBigUInt64LE(start + 4) === BigInt(entry.compressedSize) && bytes.readBigUInt64LE(start + 12) === BigInt(entry.size)
        : bytes.readUInt32LE(start + 4) === entry.compressedSize && bytes.readUInt32LE(start + 8) === entry.size;
      if (correct) return { dataAt, end: start + width };
    }
  }
  return failures.corrupt('Office ZIP data descriptor disagrees with the central directory.');
}

export class XlsxZip {
  private constructor(
    private readonly bytes: Buffer,
    private readonly entries: Map<string, Entry>,
    readonly physicalNames: readonly string[],
    private readonly centralStart: number,
    private readonly failures: ZipFailures,
    private readonly signal?: AbortSignal,
  ) {}

  static async open(bytes: Buffer, config: DocumentConfig, signal?: AbortSignal, detectionOnly = false,
    failures: ZipFailures = workbookFailures): Promise<XlsxZip> {
    aborted(signal);
    if (bytes.length > (config.maxInputBytes ?? DEFAULT_CONFIG.maxInputBytes)) failures.tooLarge('Office package exceeds its input byte budget.');
    const end = zipEnd(bytes, failures);
    const count = bytes.readUInt16LE(end + 10), start = bytes.readUInt32LE(end + 16), size = bytes.readUInt32LE(end + 12);
    if (count === 0xffff || start === U32_MAX || size === U32_MAX || bytes.readUInt16LE(end + 4) || bytes.readUInt16LE(end + 6)) {
      failures.corrupt('ZIP64 directories and split Office ZIP archives are unsupported.');
    }
    if (count !== bytes.readUInt16LE(end + 8) || start + size !== end) failures.corrupt('Office ZIP central directory has invalid bounds.');
    if (count > (config.maxArchiveEntries ?? DEFAULT_CONFIG.maxArchiveEntries)) failures.tooLarge('Office ZIP exceeds its entry count budget.');
    const entries = new Map<string, Entry>(), physicalNames: string[] = [], spans: [number, number][] = [];
    let at = start, total = 0;
    for (let index = 0; index < count; index++) {
      if (index % 256 === 0) {
        await yieldLoop();
        aborted(signal);
      }
      if (at + 46 > end || bytes.readUInt32LE(at) !== CENTRAL_SIGNATURE) failures.corrupt('Office ZIP central entry is truncated.');
      const flags = bytes.readUInt16LE(at + 8), method = bytes.readUInt16LE(at + 10), crc = bytes.readUInt32LE(at + 16);
      const compressedSize = bytes.readUInt32LE(at + 20), expanded = bytes.readUInt32LE(at + 24);
      const nameEnd = at + 46 + bytes.readUInt16LE(at + 28);
      const next = nameEnd + bytes.readUInt16LE(at + 30) + bytes.readUInt16LE(at + 32);
      const localOffset = bytes.readUInt32LE(at + 42);
      if (next > end || bytes.readUInt16LE(at + 34) || localOffset + 30 > start) failures.corrupt('Office ZIP central entry has invalid bounds.');
      const rawName = bytes.subarray(at + 46, nameEnd), name = entryName(rawName, flags, failures);
      const entry = { name, size: expanded, crc, flags, method, compressedSize, localOffset, centralOffset: at, centralEnd: next, rawName };
      // Some Office ZIP generators emit a 0-byte root directory entry '/'.
      // Validate its local header and byte span, then ignore it as a non-member directory marker.
      const rootDirMarker = name === '/' && expanded === 0;
      if (!rootDirMarker) {
        checkName(name, failures);
        for (const key of equivalentNames(name, rawName, flags)) {
          if (entries.has(key)) failures.corrupt('Office ZIP contains duplicate or ambiguous member names.');
          entries.set(key, entry);
        }
        physicalNames.push(name);
      }
      if (!detectionOnly) {
        checkCompression(entry, failures);
        total += expanded;
        if (total > (config.maxUncompressedBytes ?? DEFAULT_CONFIG.maxUncompressedBytes)
          || expanded > (config.maxArtifactBytes ?? Infinity)) {
          failures.tooLarge('Office ZIP exceeds its expansion budget.');
        }
        spans.push([localOffset, localMember(bytes, entry, start, failures).end]);
      }
      at = next;
    }
    if (at !== end) failures.corrupt('Office ZIP central directory has inconsistent entry count.');
    spans.sort((left, right) => left[0] - right[0]);
    if (spans.some((span, index) => index > 0 && span[0] < spans[index - 1]![1])) failures.corrupt('Office ZIP members overlap.');
    return new XlsxZip(bytes, entries, physicalNames, start, failures, signal);
  }

  has(name: string): boolean {
    return this.physicalName(name) !== undefined;
  }

  physicalName(name: string): string | undefined {
    return name.endsWith('/') ? undefined : this.entries.get(asciiFold(name))?.name;
  }

  size(name: string): number | undefined {
    return name.endsWith('/') ? undefined : this.entries.get(asciiFold(name))?.size;
  }

  async replace(parts: ReadonlyMap<string, Buffer>, config: DocumentConfig, signal?: AbortSignal): Promise<Buffer> {
    const end = this.bytes.length;
    const local: Buffer[] = [], central: Buffer[] = [];
    let localSize = 0, centralSize = 0, expanded = 0;
    const compressedLimit = Math.min(config.maxInputBytes, config.maxArtifactBytes);
    for (const name of this.physicalNames) {
      aborted(signal);
      const entry = this.entries.get(asciiFold(name))!;
      const original = localMember(this.bytes, entry, this.centralStart, this.failures);
      let header = Buffer.from(this.bytes.subarray(entry.centralOffset, entry.centralEnd));
      header.writeUInt32LE(localSize, 42);
      const replacement = parts.get(name);
      if (replacement) {
        if (replacement.length > config.maxArtifactBytes || expanded + replacement.length > (config.maxUncompressedBytes ?? DEFAULT_CONFIG.maxUncompressedBytes)) {
          this.failures.tooLarge('Prepared Office ZIP member exceeds its byte budget.');
        }
        const zipped = await compressMember(replacement);
        const packed = zipped.length && zipped.length < replacement.length ? zipped : replacement;
        const flags = entry.flags & 0x0800, method = packed === zipped ? 8 : 0, crc = crc32(replacement);
        const record = Buffer.alloc(30 + entry.rawName.length);
        record.writeUInt32LE(LOCAL_SIGNATURE);
        record.writeUInt16LE(20, 4);
        record.writeUInt16LE(flags, 6);
        record.writeUInt16LE(method, 8);
        this.bytes.copy(record, 10, entry.localOffset + 10, entry.localOffset + 14);
        record.writeUInt32LE(crc, 14);
        record.writeUInt32LE(packed.length, 18);
        record.writeUInt32LE(replacement.length, 22);
        record.writeUInt16LE(entry.rawName.length, 26);
        entry.rawName.copy(record, 30);
        header = header.subarray(0, 46 + entry.rawName.length);
        header.writeUInt16LE(20, 6);
        header.writeUInt16LE(flags, 8);
        header.writeUInt16LE(method, 10);
        header.writeUInt32LE(crc, 16);
        header.writeUInt32LE(packed.length, 20);
        header.writeUInt32LE(replacement.length, 24);
        header.writeUInt16LE(0, 30);
        header.writeUInt16LE(0, 32);
        local.push(record, packed);
        localSize += record.length + packed.length;
      } else {
        local.push(this.bytes.subarray(entry.localOffset, original.end));
        localSize += original.end - entry.localOffset;
      }
      const size = replacement?.length ?? entry.size;
      centralSize += header.length;
      expanded += size;
      if (expanded > (config.maxUncompressedBytes ?? DEFAULT_CONFIG.maxUncompressedBytes) || size > config.maxArtifactBytes ||
        localSize + centralSize + 22 > compressedLimit) this.failures.tooLarge('Prepared Office ZIP exceeds its byte budget.');
      central.push(header);
    }
    const footer = Buffer.from(this.bytes.subarray(zipEnd(this.bytes, this.failures), end));
    if (localSize + centralSize + footer.length > compressedLimit) this.failures.tooLarge('Prepared Office ZIP exceeds its byte budget.');
    footer.writeUInt32LE(centralSize, 12);
    footer.writeUInt32LE(localSize, 16);
    aborted(signal);
    return Buffer.concat([...local, ...central, footer], localSize + centralSize + footer.length);
  }

  async *read(name: string, maxBytes: number): AsyncGenerator<Buffer> {
    const { failures } = this;
    aborted(this.signal);
    const entry = this.entries.get(asciiFold(name));
    if (!entry) return failures.corrupt('An Office package relationship points to a missing part.');
    checkCompression(entry, failures);
    if (entry.size > maxBytes) return failures.tooLarge('Office part exceeds its remaining byte budget.');
    const { dataAt } = localMember(this.bytes, entry, this.centralStart, failures);
    const packed = this.bytes.subarray(dataAt, dataAt + entry.compressedSize);
    let actual = 0, crc = 0;
    try {
      for await (const chunk of zipMemberChunks(packed, entry.method, entry.size, this.signal)) {
        actual += chunk.length;
        if (actual > entry.size) failures.corrupt('Office ZIP member expanded beyond its declared size.');
        crc = crc32(chunk, crc);
        yield chunk;
      }
    } catch (error) {
      if (error instanceof DocumentError) throw error;
      return failures.corrupt('Office ZIP member cannot be decompressed.');
    }
    if (actual !== entry.size || crc !== entry.crc) failures.corrupt('Office ZIP member has a checksum or size mismatch.');
  }

  readSync(name: string, maxBytes: number): Buffer {
    const { failures } = this;
    aborted(this.signal);
    const entry = this.entries.get(asciiFold(name));
    if (!entry) return failures.corrupt('An Office package relationship points to a missing part.');
    checkCompression(entry, failures);
    if (entry.size > maxBytes) return failures.tooLarge('Office part exceeds its remaining byte budget.');
    const { dataAt } = localMember(this.bytes, entry, this.centralStart, failures);
    const packed = this.bytes.subarray(dataAt, dataAt + entry.compressedSize);
    let content: Buffer;
    if (entry.method === 0) content = packed;
    else {
      try { content = inflateRawSync(packed, { maxOutputLength: Math.max(entry.size, 1) }); }
      catch { return failures.corrupt('Office ZIP member cannot be decompressed.'); }
    }
    if (content.length !== entry.size || crc32(content) !== entry.crc) {
      failures.corrupt('Office ZIP member has a checksum or size mismatch.');
    }
    return content;
  }
}

function checkCompression(entry: Entry, failures: ZipFailures) {
  if (entry.flags & 0x2041) failures.encrypted('Encrypted Office ZIP entries are unsupported.');
  if ((entry.flags & ~0x080e) || (entry.method !== 0 && entry.method !== 8) || entry.size === U32_MAX
    || entry.compressedSize === U32_MAX || (entry.method === 0 && entry.compressedSize !== entry.size)) {
    failures.corrupt('Office ZIP member has unsupported encoding or compression.');
  }
}
