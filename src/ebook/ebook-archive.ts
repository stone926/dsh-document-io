import { crc32, inflateRawSync } from 'node:zlib';
import { inspectEbookZip, type ZipEntry } from './ebook-format.js';
import { DocumentError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';

const corrupt = (message: string): never => { throw new DocumentError('DOCUMENT_CORRUPT', message, { backend: 'node-ebook' }); };

export class EbookArchive {
  readonly entries: readonly ZipEntry[];
  readonly byName = new Map<string, ZipEntry>();

  constructor(private readonly bytes: Buffer, config: Pick<DocumentConfig, 'maxArchiveEntries' | 'maxUncompressedBytes'>) {
    this.entries = inspectEbookZip(bytes, config);
    for (const entry of this.entries) {
      this.byName.set(entry.name, entry);
      for (const alias of entry.aliases ?? []) this.byName.set(alias, entry);
    }
  }

  read(entry: ZipEntry, maxBytes: number): Buffer {
    return readEbookZipEntry(this.bytes, entry, maxBytes);
  }
}

export function readEbookZipEntry(bytes: Buffer, entry: ZipEntry, maxBytes: number): Buffer {
  if (![entry.dataOffset, entry.compressedSize].every(value => Number.isSafeInteger(value) && value >= 0)
      || entry.dataOffset + entry.compressedSize > bytes.length) corrupt('EPUB resource byte range is invalid.');
  const compressed = bytes.subarray(entry.dataOffset, entry.dataOffset + entry.compressedSize);
  return decodeEbookZipMember(compressed, entry, maxBytes);
}

export function decodeEbookZipMember(compressed: Buffer, entry: Pick<ZipEntry, 'method' | 'size' | 'crc'> & { name?: string }, maxBytes: number): Buffer {
  if (!Number.isSafeInteger(maxBytes) || maxBytes < 1 || entry.size > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'EPUB resource exceeds its byte budget.', { backend: 'node-ebook' });
  if (!Number.isSafeInteger(entry.size) || entry.size < 0) corrupt('EPUB resource byte range is invalid.');
  const member = entry.name === undefined ? '.' : `: ${entry.name}.`;
  let value: Buffer;
  if (entry.method === 0) value = compressed;
  else if (entry.method === 8) {
    try {
      value = inflateRawSync(compressed, { maxOutputLength: Math.max(1, entry.size) });
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ERR_BUFFER_TOO_LARGE') corrupt(`EPUB resource expanded beyond its declared size${member}`);
      return corrupt(`EPUB resource decompression failed${member}`);
    }
  } else return corrupt('Unsupported EPUB compression.');
  if (value.length !== entry.size || crc32(value) !== entry.crc) corrupt(`EPUB resource checksum/size mismatch${member}`);
  return value;
}
