import { createHash } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { lstat, open, unlink } from 'node:fs/promises';
import { resolve } from 'node:path';
import { openCfb, type CfbEntry, type CfbFile } from '../cfb/cfb-file.js';
import { CfbProofError } from '../cfb/cfb-source.js';
import { DocBinaryTextError, readDocPieces } from './doc-binary-pieces.js';
import { hashBookmarkBytes, isBookmarkHash, isFieldFacts, prepareBookmarkCandidates } from './doc-bookmark-candidates.js';
import { bookmarkCountLimit, bookmarkPairOffset, bookmarkPairs, encodeBookmarkTables, foldBookmarkName, readBookmarkTables } from './doc-bookmark-tables.js';
import type { DocBookmarkRecord } from './doc-bookmark-tables.js';
import { declineBookmark, DocBookmarkError, requireBookmarkRange } from './doc-bookmark-types.js';
import type { DocBookmarkCandidateAccounting, DocBookmarkConfig, DocBookmarkDiagnostic, DocBookmarkLoss, DocBookmarkMarker } from './doc-bookmark-types.js';
import { DocFieldError } from './doc-fields-structures.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { EquationError } from '../word/word-equation-stream.js';

export type { DocBookmarkConfig } from './doc-bookmark-types.js';

const MIB = 1024 ** 2;
const SPECIFICATIONS = {
  CFBHeader: 'https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/05060311-bfce-4b12-874d-71fd4ce63aea',
  CFBStreams: 'https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/b089deda-be20-4b4a-aad5-fbe68bb19672',
  CFBDirectory: 'https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/a94d7445-c4be-49cd-b6b9-2f4abc663817',
  CFBDirectoryComparison: 'https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/d30e462c-5f8a-435b-9c4c-cc0b9ea89956',
  SttbfBkmk: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/a65c98b7-8ca6-4220-9850-51703696f3ee',
  PlcfBkf: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/82702014-0081-40af-8d4e-421db135f3ff',
  PlcfBkl: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/1c65c62e-2c88-4a85-8207-c7ec735fa7d8',
  FBKF: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/4dfad7b0-37bb-443a-8933-3bb79d2c5994',
  BKC: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/b59cbd01-2391-4b70-994c-b58104d3f4c0',
  PlcPcd: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/1caae71f-35c4-49d7-adf0-af5fc766331c',
  Selection: 'https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/8d8fece5-bdbc-4258-8457-916540075e3f',
};
const BOUNDARIES = [
  'Preparation uses CFB v3 regular WordDocument and Table streams.',
  'Table extension allocates new sectors and grows FAT and DIFAT as needed. The integrity check compares all original stream bytes outside the Table append and the bookmark FIB pairs.',
  'Preparation verifies Unicode bookmark names, ordinary range flags and all document-part sentinels.',
  'The candidate budget follows source CP order and records the omitted count as a known loss. Fresh admission and representation determine whether each candidate receives a marker.',
  'OLE markers require one cached U+0001 and complete native equation interpretation. EQ display markers require independently reverified instruction and style identity and visibility, with no cached result.',
  'Picture markers require one cached U+0001, independently reverified PICF PNG identity, primary-display pib role and accepted source visibility.',
  'Normalized identity requires unique matching boundaries and independent verification of their enclosed content.',
];

export interface DocBookmarkPreparation extends Record<string, unknown> {
  schema: 'doc-field-bookmarks-v1';
  status: 'unavailable' | 'not-needed' | 'prepared';
  changed: boolean;
  originalSha256: string | null;
  preparedSha256: string | null;
  preparedPath: string | null;
  normalizationPath: string;
  mapping: DocBookmarkMarker[];
  diagnostics: DocBookmarkDiagnostic[];
  knownLosses: DocBookmarkLoss[];
  candidateAccounting: DocBookmarkCandidateAccounting | null;
  specifications: Record<string, string>;
  boundaries: string[];
}

const errno = (error: unknown) => (error as NodeJS.ErrnoException | undefined)?.code;
const changedSource = () => declineBookmark('DOC_BOOKMARK_SOURCE_CHANGED', 'Original DOC changed during preparation.');

async function readOriginal(path: string, limit: number): Promise<Buffer> {
  const file = await open(path, 'r');
  try {
    const stat = await file.stat();
    if (!stat.isFile()) declineBookmark('DOC_BOOKMARK_SOURCE_INVALID', 'Preparation requires a regular original DOC file.');
    if (stat.size > limit) declineBookmark('DOC_BOOKMARK_BUDGET_EXCEEDED', 'Original DOC exceeds its preparation input-byte budget.');
    const bytes = Buffer.allocUnsafe(stat.size);
    for (let offset = 0; offset < bytes.length;) {
      const { bytesRead } = await file.read(bytes, offset, bytes.length - offset, offset);
      if (!bytesRead) changedSource();
      offset += bytesRead;
    }
    if ((await file.read(Buffer.alloc(1), 0, 1, bytes.length)).bytesRead) changedSource();
    return bytes;
  } finally {
    await file.close();
  }
}

async function checkOriginal(path: string, length: number, expected: string): Promise<void> {
  const digest = createHash('sha256');
  let size = 0;
  for await (const chunk of createReadStream(path, { end: length })) {
    size += (chunk as Buffer).length;
    digest.update(chunk as Buffer);
  }
  if (size !== length || digest.digest('hex') !== expected) changedSource();
}

async function writeNew(path: string, bytes: Buffer): Promise<void> {
  const file = await open(path, 'wx', 0o600).catch(error => {
    if (errno(error) === 'EEXIST') declineBookmark('DOC_BOOKMARK_OUTPUT_INVALID', 'Prepared output must be a new path distinct from the original.');
    throw error;
  });
  let identity: Awaited<ReturnType<typeof file.stat>> | undefined;
  try {
    try {
      identity = await file.stat({ bigint: true });
      await file.writeFile(bytes);
    } finally {
      await file.close();
    }
  } catch (error) {
    if (identity) {
      const current = await lstat(path, { bigint: true }).catch(missing => {
        if (errno(missing) !== 'ENOENT') throw missing;
      });
      if (current?.ino === identity.ino && current.dev === identity.dev) await unlink(path);
    }
    throw error;
  }
}

function openProof(bytes: Buffer, inputLimit: number, config: DocBookmarkConfig): CfbFile {
  return openCfb(bytes, {
    mode: 'append-proof', maxInputBytes: inputLimit, maxEntries: config.maxWordBookmarkDirectoryEntries ?? config.maxArchiveEntries,
    maxStreamBytes: config.maxWordBookmarkStreamBytes ?? config.maxUncompressedBytes ?? 256 * MIB, maxTotalStreamBytes: config.maxUncompressedBytes ?? 2048 * MIB,
    proof: { maxSectors: config.maxWordBookmarkSectors, maxChainSectors: config.maxWordBookmarkChainSectors,
      maxPathCharacters: config.maxWordBookmarkPathCharacters, maxDirectoryDepth: config.maxWordBookmarkDirectoryDepth ?? config.maxXmlDepth },
  });
}

function requiredEntry(cfb: CfbFile, name: string): CfbEntry {
  const entry = cfb.entry(name);
  if (entry?.type !== 'stream') declineBookmark('DOC_BOOKMARK_STREAM_MISSING', 'Required CFB stream is absent.', { stream: name });
  return entry;
}

function verifyStreams(original: CfbFile, prepared: CfbFile, table: CfbEntry, word: CfbEntry, expected: Buffer, appendix: Buffer): void {
  const fail = () => declineBookmark('DOC_BOOKMARK_INTEGRITY_FAILED', 'Prepared streams changed outside the allowed FIB bookmark pairs and Table append.');
  const entries = new Map(prepared.entries.map(entry => [entry.id, entry]));
  if (entries.size !== original.entries.length) fail();
  for (const entry of original.entries) {
    const check = entries.get(entry.id);
    if (!check || check.name !== entry.name || check.type !== entry.type || check.parentId !== entry.parentId) return fail();
    if (entry.type !== 'stream') continue;
    const current = prepared.stream(check)!;
    if (current.size !== entry.size + (entry === table ? appendix.length : 0)) fail();
    const source = original.stream(entry)!;
    for (let offset = 0; offset < entry.size; offset += MIB) {
      const size = Math.min(MIB, entry.size - offset);
      const bytes = entry === word ? expected.subarray(offset, offset + size) : source.read(offset, size);
      if (!current.read(offset, size).equals(bytes)) fail();
    }
    if (entry === table && !current.read(entry.size, appendix.length).equals(appendix)) fail();
  }
}

function sameRecords(left: DocBookmarkRecord[], right: DocBookmarkRecord[]): boolean {
  const key = ({ name, beginCp, endCpExclusive, flags }: DocBookmarkRecord) => JSON.stringify([name, beginCp, endCpExclusive, flags]);
  const before = new Set(left.map(key));
  return left.length === right.length && right.every(record => before.has(key(record)));
}

function diagnostic(error: unknown): DocBookmarkDiagnostic {
  const exhausted = memoryFailure(error);
  if (exhausted) throw exhausted;
  if (error instanceof DocBookmarkError || error instanceof CfbProofError || error instanceof DocFieldError || error instanceof DocumentError) {
    return { code: error.code, message: error.message.slice(0, 500), details: error.details };
  }
  if (error instanceof EquationError) return { code: error.code, message: error.message.slice(0, 500), details: {} };
  if (error instanceof DocBinaryTextError || (error instanceof Error && errno(error) && 'syscall' in error)) {
    return { code: 'DOC_BOOKMARK_PREPARATION_UNAVAILABLE', message: error.message.slice(0, 500), details: {} };
  }
  throw error;
}

export async function prepareDocBookmarks(
  source: string, outputFile: string, suppliedFields: unknown, config: DocBookmarkConfig = {}, expectedHash?: unknown,
): Promise<DocBookmarkPreparation> {
  const result: DocBookmarkPreparation = {
    schema: 'doc-field-bookmarks-v1', status: 'unavailable', changed: false, originalSha256: null, preparedSha256: null,
    preparedPath: null, normalizationPath: source, mapping: [], diagnostics: [], knownLosses: [], candidateAccounting: null,
    specifications: SPECIFICATIONS, boundaries: BOUNDARIES,
  };
  let originalCfb: CfbFile | undefined, preparedCfb: CfbFile | undefined;
  try {
    if (!Array.isArray(suppliedFields) || !suppliedFields.every(isFieldFacts)) {
      declineBookmark('DOC_BOOKMARK_FIELD_INVALID', 'Field evidence must be a bounded array of objects.');
    }
    const outputInfo = await lstat(outputFile).catch(error => {
      if (errno(error) !== 'ENOENT') throw error;
    });
    if (resolve(source) === resolve(outputFile) || outputInfo) {
      declineBookmark('DOC_BOOKMARK_OUTPUT_INVALID', 'Prepared output must be a new path distinct from the original.');
    }
    const inputLimit = config.maxInputBytes ?? 256 * MIB;
    const original = await readOriginal(source, inputLimit);
    const originalHash = result.originalSha256 = hashBookmarkBytes(original);
    const hashes = new Set(suppliedFields.map(field => field.originalSha256).filter(hash => hash != null));
    if ([...hashes].some(hash => !isBookmarkHash(hash))) {
      declineBookmark('DOC_BOOKMARK_SOURCE_HASH_MISMATCH', 'Original field hash evidence is malformed.');
    }
    const expected = expectedHash ?? (hashes.size === 1 ? hashes.values().next().value : undefined);
    if (!isBookmarkHash(expected) || expected !== originalHash || [...hashes].some(hash => hash !== originalHash)) {
      declineBookmark('DOC_BOOKMARK_SOURCE_HASH_MISMATCH', 'Preparation requires matching original source-hash evidence.');
    }
    const cfb = originalCfb = openProof(original, inputLimit, config);
    const wordEntry = requiredEntry(cfb, 'WordDocument');
    const document = cfb.stream(wordEntry)!.read(0, wordEntry.size);
    requireBookmarkRange(document, 10, 2);
    const flags = document.readUInt16LE(10);
    if (flags & 0x8100 || cfb.entry('EncryptedPackage')) {
      declineBookmark('DOC_BOOKMARK_ENCRYPTED', 'Encrypted or obfuscated DOC cannot receive plaintext identity metadata.');
    }
    const tableEntry = requiredEntry(cfb, flags & 0x0200 ? '1Table' : '0Table');
    const table = cfb.stream(tableEntry)!.read(0, tableEntry.size);
    const parsed = readDocPieces(document, table, config);
    const { mapping, diagnostics, accounting } = prepareBookmarkCandidates(cfb, document, table, parsed, suppliedFields, originalHash, config);
    result.diagnostics.push(...diagnostics);
    result.candidateAccounting = accounting;
    result.knownLosses = accounting.knownLosses;
    if (!mapping.length) {
      result.status = 'not-needed';
      return result;
    }
    const { records: old, sentinel } = readBookmarkTables(document, table, parsed, config);
    const fibStart = bookmarkPairOffset(21), fibEnd = bookmarkPairOffset(24);
    for (const piece of parsed.pieces) {
      if (piece.offset < fibEnd && piece.offset + piece.byteLength > fibStart) {
        declineBookmark('DOC_BOOKMARK_TEXT_OVERLAP', 'A live text piece overlaps the FIB bookmark pairs; annotation would change source text.',
          { pieceIndex: piece.index, offset: piece.offset, byteLength: piece.byteLength });
      }
    }
    const endpoints = new Set(old.flatMap(record => [record.beginCp, record.endCpExclusive]));
    const eligible = mapping.filter(({ beginCp, endCpExclusive, fieldSourceId }) => {
      if (!endpoints.has(beginCp) && !endpoints.has(endCpExclusive)) return true;
      result.diagnostics.push({ code: 'DOC_BOOKMARK_ENDPOINT_TIE', message: 'Existing bookmark endpoint shares the candidate boundary; this field is not annotated.',
        details: { fieldSourceId, beginCp, endCpExclusive } });
      return false;
    });
    if (!eligible.length) {
      result.status = 'not-needed';
      return result;
    }
    if (old.length + eligible.length > bookmarkCountLimit(config)) {
      declineBookmark('DOC_BOOKMARK_BUDGET_EXCEEDED', 'Combined bookmark count exceeds its supported budget.');
    }
    const names = new Set(old.map(entry => foldBookmarkName(entry.name)));
    for (const entry of eligible) {
      const name = foldBookmarkName(entry.name);
      if (names.has(name)) declineBookmark('DOC_BOOKMARK_NAME_COLLISION', 'A source identity marker collides with an existing bookmark name.');
      names.add(name);
    }
    const added = eligible.map(entry => ({ ...entry, flags: 0x4000 }));
    const tables = encodeBookmarkTables(old, added, sentinel);
    const appendix = Buffer.concat(tables);
    if (appendix.length > (config.maxWordBookmarkAppendBytes ?? config.maxArtifactBytes ?? 64 * MIB)) {
      declineBookmark('DOC_BOOKMARK_BUDGET_EXCEEDED', 'Bookmark append metadata exceeds its byte budget.');
    }
    const expectedWord = Buffer.from(document);
    let cursor = table.length;
    const changes = bookmarkPairs.map((index, part) => {
      const size = tables[part]!.length;
      const offset = bookmarkPairOffset(index);
      expectedWord.writeUInt32LE(cursor, offset);
      expectedWord.writeUInt32LE(size, offset + 4);
      cursor += size;
      return { offset, bytes: expectedWord.subarray(offset, offset + 8) };
    });
    const outputLimit = config.maxWordBookmarkPreparedBytes ?? inputLimit;
    const { bytes, ...allocation } = cfb.appendStream(tableEntry, appendix, { entry: wordEntry, changes }, {
      maxAppendedSectors: config.maxWordBookmarkAppendSectors, maxPreparedBytes: outputLimit,
    });
    const check = preparedCfb = openProof(bytes, outputLimit, config);
    verifyStreams(cfb, check, tableEntry, wordEntry, expectedWord, appendix);
    const preparedTable = check.stream(tableEntry.name)!;
    const preserved = readBookmarkTables(expectedWord, preparedTable, parsed, config);
    if (preserved.sentinel !== sentinel || !sameRecords([...old, ...added], preserved.records)) {
      declineBookmark('DOC_BOOKMARK_INTEGRITY_FAILED', 'Prepared bookmark records did not round-trip exactly.');
    }
    const preparedHash = hashBookmarkBytes(bytes);
    await checkOriginal(source, original.length, originalHash);
    await writeNew(outputFile, bytes);
    Object.assign(result, { status: 'prepared', changed: true, preparedSha256: preparedHash, preparedPath: outputFile,
      normalizationPath: outputFile, mapping: eligible, allocation: { originalBytes: original.length, preparedBytes: bytes.length,
        appendedTableBytes: appendix.length, ...allocation, originalBookmarkCount: old.length, preparedBookmarkCount: preserved.records.length },
      integrity: { allOtherStreamsUnchanged: true, originalTablePrefixUnchanged: true,
        wordDocumentChanges: 'bookmark FIB pairs 21/22/23 only', originalSourceUnchanged: true } });
  } catch (error) {
    result.diagnostics.push(diagnostic(error));
  } finally {
    preparedCfb?.close();
    originalCfb?.close();
  }
  return result;
}
