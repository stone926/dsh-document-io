import { crc32 } from 'node:zlib';
import { zipMemberChunks } from '../zip-inflate.js';
import { DEFAULT_CONFIG } from '../config.js';
import type { OfficeConversionExportFormat, OpenDocumentFormat } from '../document-formats.js';
import { DocumentError, aborted, abortError } from '../errors.js';

type OoxmlFormat = Exclude<OfficeConversionExportFormat, 'pdf' | OpenDocumentFormat>;
interface ArchiveLimits { maxArchiveEntries?: number; maxUncompressedBytes?: number; signal?: AbortSignal; stage?: 'convert' | 'recalculate' }

const mains: Record<OoxmlFormat, string> = { docx: 'word/document.xml', xlsx: 'xl/workbook.xml', pptx: 'ppt/presentation.xml' };
const types: Record<OoxmlFormat, string> = { docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml' };
const odfMimes: Record<OpenDocumentFormat, string> = {
  odt: 'application/vnd.oasis.opendocument.text',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  odp: 'application/vnd.oasis.opendocument.presentation',
};

function outputInvalidReason(stage: ArchiveLimits['stage']) {
  return stage === 'recalculate' ? 'recalculation-output-invalid' : 'conversion-output-invalid';
}

async function validateZipContainer(
  bytes: Uint8Array,
  { maxArchiveEntries = DEFAULT_CONFIG.maxArchiveEntries, maxUncompressedBytes = DEFAULT_CONFIG.maxUncompressedBytes, signal, stage = 'convert' }: ArchiveLimits,
  defaultMessage: string,
  inspectChunk: (name: string, chunk: Buffer, carry: string) => string,
  verifyMembers: (members: ReadonlyMap<string, number>) => boolean,
) {
  const invalid = (message = defaultMessage) =>
    new DocumentError('DOCUMENT_INVALID_OUTPUT', message, { stage, backend: 'dsh-office-kit', reason: outputInvalidReason(stage) });
  try {
    if (!(bytes instanceof Uint8Array)) throw invalid();
    const data = Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    aborted(signal);
    let eocd = -1;
    for (let pos = data.length - 22; pos >= Math.max(0, data.length - 65557); pos--) {
      if (data.readUInt32LE(pos) === 0x06054b50 && pos + 22 + data.readUInt16LE(pos + 20) === data.length) { eocd = pos; break; }
    }
    if (eocd < 0 || data.readUInt16LE(eocd + 4) !== 0 || data.readUInt16LE(eocd + 6) !== 0) throw invalid();
    const count = data.readUInt16LE(eocd + 10);
    const centralSize = data.readUInt32LE(eocd + 12);
    let pos = data.readUInt32LE(eocd + 16);
    if (count === 0xffff || count !== data.readUInt16LE(eocd + 8) || count > maxArchiveEntries || pos + centralSize !== eocd) throw invalid();
    const members = new Map<string, number>();
    let expanded = 0;
    const spans: Array<[number, number]> = [];
    for (let index = 0; index < count; index++) {
      aborted(signal);
      if (pos + 46 > eocd || data.readUInt32LE(pos) !== 0x02014b50) throw invalid();
      const flags = data.readUInt16LE(pos + 8);
      const method = data.readUInt16LE(pos + 10);
      const expectedCrc = data.readUInt32LE(pos + 16);
      const compressedSize = data.readUInt32LE(pos + 20);
      const size = data.readUInt32LE(pos + 24);
      const nameLength = data.readUInt16LE(pos + 28), extraLength = data.readUInt16LE(pos + 30), commentLength = data.readUInt16LE(pos + 32);
      const local = data.readUInt32LE(pos + 42);
      const end = pos + 46 + nameLength + extraLength + commentLength;
      if (end > eocd || flags & 1 || ![0, 8].includes(method) || size === 0xffffffff || compressedSize === 0xffffffff || local + 30 > data.readUInt32LE(eocd + 16)) throw invalid();
      const name = data.subarray(pos + 46, pos + 46 + nameLength).toString('utf8');
      if (!name || name.includes('\\') || name.includes('\0') || name.startsWith('/') || name.split('/').some(part => part === '..' || part === '.') || members.has(name)) throw invalid();
      if (data.readUInt32LE(local) !== 0x04034b50 || data.readUInt16LE(local + 6) !== flags || data.readUInt16LE(local + 8) !== method) throw invalid();
      const localNameLength = data.readUInt16LE(local + 26);
      const start = local + 30 + localNameLength + data.readUInt16LE(local + 28);
      if (data.subarray(local + 30, local + 30 + localNameLength).toString('utf8') !== name || start + compressedSize > data.readUInt32LE(eocd + 16)) throw invalid();
      expanded += size;
      const containerLabel = stage === 'convert' ? 'Converted archive' : 'Recalculated OOXML';
      if (expanded > maxUncompressedBytes) throw invalid(`${containerLabel} exceeds its uncompressed archive budget.`);
      const packed = data.subarray(start, start + compressedSize);
      let actualSize = 0, crc = 0, carry = '';
      for await (const content of zipMemberChunks(packed, method, size, signal)) {
        aborted(signal);
        actualSize += content.length;
        if (actualSize > size) throw invalid(`${containerLabel} expanded beyond its declared member size.`);
        crc = crc32(content, crc);
        if (name.endsWith('.xml') || name.endsWith('.rels')) {
          const text = carry + content.toString('utf8');
          if (/<!DOCTYPE|<!ENTITY/i.test(text)) throw invalid();
          carry = inspectChunk(name, content, text);
        } else {
          carry = inspectChunk(name, content, carry);
        }
      }
      if (actualSize !== size || crc !== expectedCrc) throw invalid();
      members.set(name, size);
      spans.push([local, start + compressedSize]);
      pos = end;
    }
    spans.sort((a, b) => a[0] - b[0]);
    if (spans.some((span, index) => index && span[0] < spans[index - 1]![1]) || pos !== eocd || !verifyMembers(members)) throw invalid();
    aborted(signal);
    return { entries: count, uncompressedBytes: expanded };
  } catch (error) { if (signal?.aborted) throw abortError(); if (error instanceof DocumentError) throw error; throw invalid(); }
}

export async function validateOoxmlOutput(bytes: Uint8Array, format: OoxmlFormat, limits: ArchiveLimits = {}) {
  let targetContentType = false, targetPart = false;
  return validateZipContainer(
    bytes,
    limits,
    'The Office output does not contain a complete target OOXML container.',
    (name, _chunk, text) => {
      if (name === '[Content_Types].xml') {
        targetContentType ||= text.includes(types[format]);
        targetPart ||= text.includes(`/${mains[format]}`);
      }
      return name.endsWith('.xml') || name.endsWith('.rels') ? text.slice(-512) : '';
    },
    members => Boolean(members.get(mains[format]) && members.get('_rels/.rels') && targetContentType && targetPart),
  );
}

export async function validateOpenDocument(bytes: Uint8Array, format: OpenDocumentFormat, limits: ArchiveLimits = {}) {
  const expectedMime = odfMimes[format];
  let actualMime = '';
  let mimeOverflow = false;
  return validateZipContainer(
    bytes,
    limits,
    `The Office output does not contain a complete ${format.toUpperCase()} OpenDocument container.`,
    (name, chunk, text) => {
      if (name === 'mimetype') {
        if (actualMime.length + chunk.length > 256) mimeOverflow = true;
        else actualMime += chunk.toString('utf8');
        return '';
      }
      return name.endsWith('.xml') || name.endsWith('.rels') ? text.slice(-512) : '';
    },
    members => !mimeOverflow && actualMime.trim() === expectedMime && Boolean(members.get('content.xml')),
  );
}
