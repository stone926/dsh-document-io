import { createHash } from 'node:crypto';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { CfbFile } from '../cfb/cfb-file.js';
import { CfbSource } from '../cfb/cfb-source.js';
import { DEFAULT_CONFIG } from '../config.js';
import type { DocBinaryConfig } from './doc-binary-source.js';
import { DOC_FIB_PAIRS, DocBinaryTextError, readDocPieces } from './doc-binary-pieces.js';
import { DocFieldError, DocFieldStructures, docFibFlags, docSprmSize, docUpperBound, fieldError, readDocPlc } from './doc-fields-structures.js';
import { readMainDocFieldControls } from './doc-fields.js';
import type { DocFieldEntry } from './doc-fields-types.js';
import { DocFkp } from './doc-styles-fkp.js';
import { DocumentError } from '../errors.js';
import type { WorkerResult } from '../worker-types.js';

const FIELD_VANISH = 0x0802;

function clearFieldVanishOffset(data: Buffer): number | undefined {
  let clear: number | undefined;
  for (let offset = 0; offset < data.length;) {
    if (offset + 2 > data.length) return;
    const opcode = data.readUInt16LE(offset), size = docSprmSize[opcode >>> 13];
    if (size === undefined || offset + 2 + size > data.length) return;
    if (opcode === FIELD_VANISH) {
      if (clear !== undefined || data[offset + 2] !== 0) return;
      clear = offset;
    }
    offset += 2 + size;
  }
  return clear;
}

function fieldVisibilityEdits(document: Buffer, table: Buffer, flags: number, config: DocBinaryConfig) {
  const parsed = readDocPieces(document, table, config);
  const structures = new DocFieldStructures(document, table, parsed, fieldError, flags);
  let propertyRecords = 0;
  const { prms, pcdFlags } = structures.pieceProperties(() => {
    if (++propertyRecords > (config.maxWordFieldPrcRecords ?? 10_000)) throw fieldError('BUDGET_EXCEEDED', 'CLX PRC record budget exceeded.');
  });
  const pieces = [...parsed.pieces].sort((left, right) => left.offset - right.offset);
  const pieceStarts = pieces.map(piece => piece.offset);
  const fibExtension = DOC_FIB_PAIRS + document.readUInt16LE(DOC_FIB_PAIRS - 2) * 8;
  const fibEnd = fibExtension + 2 + document.readUInt16LE(fibExtension) * 2;
  if (pieces.some((piece, index) => index && pieces[index - 1]!.offset + pieces[index - 1]!.byteLength > piece.offset)) return [];
  const bteLimit = config.maxWordFieldChpxBteRecords ?? 200_000;
  const [fcs, records] = readDocPlc(structures.pair(12)[0], 4, bteLimit, fieldError, 'PlcBteChpx');
  const [, paragraphs] = readDocPlc(structures.pair(13)[0], 4, bteLimit, fieldError, 'PlcBtePapx');
  const paragraphPages = new Set(paragraphs.map(record => record.readUInt32LE() & 0x3fffff));
  const pages = records.map(record => record.readUInt32LE() & 0x3fffff);
  if (pages.length > (config.maxWordFieldVisibilityPages ?? 20_000) || new Set(pages).size !== pages.length) return [];
  const fkp = new DocFkp(document, config, 'visibility');
  let fieldRanges: { starts: readonly number[]; ends: readonly number[]; provedChars: number } | undefined;

  function ordinaryBodyRun(start: number, end: number): boolean {
    const piece = pieces[docUpperBound(pieceStarts, start) - 1];
    if (!piece || end > piece.offset + piece.byteLength || prms[piece.index] || pcdFlags[piece.index]! & 4) return false;
    const { width } = piece;
    if ((start - piece.offset) % width || (end - piece.offset) % width) return false;
    const cp = piece.cpStart + (start - piece.offset) / width;
    const endCp = cp + (end - start) / width;
    if (endCp > parsed.mainChars) return false;
    if (!fieldRanges) {
      const entries: DocFieldEntry[] = [];
      const { provedChars } = readMainDocFieldControls(structures, structures.pair(16), config, entries, cp => structures.code(cp), true);
      const outer = entries.filter(entry => !entry.depth);
      fieldRanges = { starts: outer.map(entry => entry.beginCp), ends: outer.map(entry => entry.endCp! + 1), provedChars };
    }
    const nextField = fieldRanges.starts[docUpperBound(fieldRanges.ends, cp)];
    if (endCp > fieldRanges.provedChars || (nextField !== undefined && nextField < endCp)) return false;
    for (let fc = start; fc < end; fc += width) {
      const code = document.readUIntLE(fc, width);
      if (code < 0x20 || (code >= 0x7f && code <= 0x9f)) return false;
    }
    return true;
  }

  const edits: { offset: number; bytes: Buffer }[] = [];
  for (const [index, page] of pages.entries()) {
    const pageStart = 512 * page, pageEnd = pageStart + 512;
    const lastPiece = pieces[docUpperBound(pieceStarts, pageEnd - 1) - 1];
    if (pageStart < fibEnd || paragraphPages.has(page) || (lastPiece && lastPiece.offset + lastPiece.byteLength > pageStart)) continue;
    const candidates = new Map<number, { data: Buffer; clear: number } | null>();
    for (const run of fkp.characterRuns(page)) {
      const { offset, data, end, start } = run;
      const candidate = candidates.get(offset);
      if (candidate === null) continue;
      const clear = candidate?.clear ?? clearFieldVanishOffset(data);
      const confirmed = clear !== undefined && start >= fcs[index]! && end <= fcs[index + 1]! && ordinaryBodyRun(start, end);
      candidates.set(offset, confirmed ? { data, clear } : null);
    }
    for (const [offset, candidate] of candidates) {
      if (!candidate) continue;
      const { data, clear } = candidate;
      const bytes = Buffer.alloc(data.length + 1);
      bytes[0] = data.length - 3;
      data.copy(bytes, 1, 0, clear);
      data.copy(bytes, 1 + clear, clear + 3);
      edits.push({ offset: offset - 1, bytes });
    }
  }
  return edits;
}

export function prepareDocFieldVisibility(source: string, outputDir: string, config: DocBinaryConfig): WorkerResult {
  const maxInputBytes = config.maxInputBytes ?? DEFAULT_CONFIG.maxInputBytes;
  const input = new CfbSource(source, 'streams', maxInputBytes, false);
  try {
    const cfb = new CfbFile(input, { maxEntries: config.maxArchiveEntries ?? DEFAULT_CONFIG.maxArchiveEntries,
      maxStreamBytes: maxInputBytes, maxTotalStreamBytes: maxInputBytes });
    const word = cfb.stream('WordDocument');
    if (!word || cfb.entry('EncryptedPackage')) return { modified: false };
    const document = word.read(0, word.size), flags = docFibFlags(document, fieldError);
    if (flags & (0x0100 | 0x8000)) return { modified: false };
    const table = cfb.stream(flags & 0x0200 ? '1Table' : '0Table');
    if (!table) return { modified: false };
    const edits = fieldVisibilityEdits(document, table.read(0, table.size), flags, config);
    if (!edits.length) return { modified: false };
    const bytes = input.read(0, input.size);
    const sourceSha256 = createHash('sha256').update(bytes).digest('hex');
    for (const edit of edits) word.writeInto(bytes, edit.offset, edit.bytes);
    const preparedSha256 = createHash('sha256').update(bytes).digest('hex');
    const name = 'field-visibility.doc';
    mkdirSync(outputDir, { recursive: true, mode: 0o700 });
    writeFileSync(join(outputDir, name), bytes, { flag: 'wx', mode: 0o600 });
    return { modified: true, sourceSha256, preparedSha256, artifacts: { source: name }, fieldVisibilityEdits: edits.length };
  } catch (error) {
    if (error instanceof DocBinaryTextError || error instanceof DocFieldError || error instanceof DocumentError &&
        ['DOCUMENT_CORRUPT', 'DOCUMENT_TOO_LARGE'].includes(error.code)) return { modified: false };
    throw error;
  } finally {
    input.close();
  }
}
