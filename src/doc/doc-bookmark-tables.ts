import { memoryFailure } from '../errors.js';
import type { CfbStream } from '../cfb/cfb-file.js';
import { DOC_FIB_PAIRS, type DocTextPieces } from './doc-binary-pieces.js';
import { declineBookmark, requireBookmarkRange, type DocBookmarkConfig } from './doc-bookmark-types.js';

export const bookmarkPairs = [21, 22, 23] as const;
export const bookmarkPairOffset = (index: number) => DOC_FIB_PAIRS + index * 8;
export const bookmarkCountLimit = (config: DocBookmarkConfig) => Math.min(0x3ffb, config.maxWordBookmarks ?? 16000);

export interface DocBookmarkRecord {
  name: string;
  beginCp: number;
  endCpExclusive: number;
  flags: number;
  oldEndOrder?: number;
}

const utf16 = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });

export function foldBookmarkName(name: string): string {
  return Array.from(name, character => {
    const point = character.codePointAt(0)!;
    if (point === 0x131) return character;
    if (point === 0x1e9e) return 'ss';
    if ((point >= 0x13a0 && point <= 0x13fd) || (point >= 0xab70 && point <= 0xabbf)) return character.toUpperCase();
    return character.toUpperCase().toLowerCase();
  }).join('');
}

export function readBookmarkTables(document: Buffer, table: Buffer | CfbStream, parsed: DocTextPieces, config: DocBookmarkConfig) {
  const [namesRaw, startsRaw, endsRaw] = bookmarkPairs.map(index => {
    const at = bookmarkPairOffset(index);
    const start = document.readUInt32LE(at);
    const size = document.readUInt32LE(at + 4);
    if (!size) return Buffer.alloc(0);
    if (Buffer.isBuffer(table)) {
      requireBookmarkRange(table, start, size);
      return table.subarray(start, start + size);
    }
    if (start + size > table.size) {
      declineBookmark('DOC_BOOKMARK_RANGE_INVALID', 'Preparation structure is outside its stream.', { offset: start, byteLength: size });
    }
    return table.read(start, size);
  }) as [Buffer, Buffer, Buffer];
  const { body, reserved, ...otherStories } = parsed.storyLengths;
  const extraLengths = Object.values(otherStories);
  const expectedTotal = extraLengths.reduce((total, length) => total + length, body) + Number(extraLengths.some(Boolean));
  if (reserved) declineBookmark('DOC_BOOKMARK_STORY_BOUNDS', 'Reserved FIB story extent must be zero.');
  if (parsed.totalChars !== expectedTotal || parsed.totalChars >= 0x7ffffffe) {
    declineBookmark('DOC_BOOKMARK_STORY_BOUNDS', 'CLX and FIB document-part extents do not agree.');
  }
  const sentinel = parsed.totalChars + 1;
  const records: DocBookmarkRecord[] = [];
  if (!(namesRaw.length || startsRaw.length || endsRaw.length)) return { records, sentinel };
  if (!(namesRaw.length && startsRaw.length && endsRaw.length)) {
    declineBookmark('DOC_BOOKMARK_TABLE_UNSUPPORTED', 'Bookmark names/start/end tables must all be present.');
  }
  requireBookmarkRange(namesRaw, 0, 6);
  if (namesRaw.readUInt16LE(0) !== 0xffff || namesRaw.readUInt16LE(4) !== 0) {
    declineBookmark('DOC_BOOKMARK_TABLE_UNSUPPORTED', 'Only extended Unicode bookmark names without extra data are supported.');
  }
  const count = namesRaw.readUInt16LE(2);
  if (count > bookmarkCountLimit(config)) declineBookmark('DOC_BOOKMARK_BUDGET_EXCEEDED', 'Bookmark count exceeds its supported budget.');
  if (startsRaw.length !== 8 * count + 4 || endsRaw.length !== 4 * count + 4) {
    declineBookmark('DOC_BOOKMARK_TABLE_INVALID', 'Bookmark PLC counts disagree with the name table.');
  }
  for (const coordinates of [startsRaw, endsRaw]) {
    let last = 0;
    for (let index = 0; index < count; index++) {
      const cp = coordinates.readUInt32LE(index * 4);
      if (cp < last || cp >= sentinel) declineBookmark('DOC_BOOKMARK_TABLE_INVALID', 'Bookmark coordinates or document-part sentinels are invalid.');
      last = cp;
    }
    if (coordinates.readUInt32LE(count * 4) !== sentinel) {
      declineBookmark('DOC_BOOKMARK_TABLE_INVALID', 'Bookmark coordinates or document-part sentinels are invalid.');
    }
  }
  const names = new Set<string>();
  const indexes = new Set<number>();
  let cursor = 6;
  for (let i = 0; i < count; i++) {
    requireBookmarkRange(namesRaw, cursor, 2);
    const units = namesRaw.readUInt16LE(cursor);
    cursor += 2;
    if (units < 1 || units > 39) {
      declineBookmark('DOC_BOOKMARK_TABLE_UNSUPPORTED', 'Bookmark name length is outside the supported 1..39 UTF-16-unit profile.');
    }
    requireBookmarkRange(namesRaw, cursor, units * 2);
    let name: string;
    try { name = utf16.decode(namesRaw.subarray(cursor, cursor + units * 2)); }
    catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      declineBookmark('DOC_BOOKMARK_TABLE_INVALID', 'Bookmark name contains malformed UTF-16.');
    }
    cursor += units * 2;
    const key = foldBookmarkName(name);
    if (name.includes('\0') || names.has(key)) declineBookmark('DOC_BOOKMARK_TABLE_INVALID', 'Bookmark names contain NUL or are ambiguous.');
    names.add(key);
    const recordAt = 4 * (count + 1 + i);
    const oldEndOrder = startsRaw.readUInt16LE(recordAt);
    const flags = startsRaw.readUInt16LE(recordAt + 2);
    if (oldEndOrder >= count || indexes.has(oldEndOrder) || flags & 0x8080) {
      declineBookmark('DOC_BOOKMARK_TABLE_UNSUPPORTED', 'Bookmark end indexes, public or column flags are unsupported.');
    }
    indexes.add(oldEndOrder);
    const beginCp = startsRaw.readUInt32LE(i * 4);
    const endCpExclusive = endsRaw.readUInt32LE(oldEndOrder * 4);
    if (beginCp > endCpExclusive) declineBookmark('DOC_BOOKMARK_TABLE_INVALID', 'Bookmark end precedes its start.');
    records.push({ name, beginCp, endCpExclusive, flags, oldEndOrder });
  }
  if (cursor !== namesRaw.length) declineBookmark('DOC_BOOKMARK_TABLE_INVALID', 'Bookmark name table has unexplained trailing data.');
  return { records, sentinel };
}

export function encodeBookmarkTables(old: DocBookmarkRecord[], added: DocBookmarkRecord[], sentinel: number): [Buffer, Buffer, Buffer] {
  const starts = [...old, ...added].sort((a, b) => a.beginCp - b.beginCp);
  const oldEnds = [...old].sort((a, b) => a.oldEndOrder! - b.oldEndOrder!);
  const ends = [...oldEnds, ...added].sort((a, b) => a.endCpExclusive - b.endCpExclusive);
  const endIndexes = new Map(ends.map((record, index) => [record, index]));
  const count = starts.length;
  const names = Buffer.alloc(6 + starts.reduce((size, record) => size + 2 + record.name.length * 2, 0));
  names.writeUInt16LE(0xffff, 0);
  names.writeUInt16LE(count, 2);
  const bkf = Buffer.alloc(8 * count + 4);
  const bkl = Buffer.alloc(4 * count + 4);
  let cursor = 6;
  starts.forEach((record, index) => {
    names.writeUInt16LE(record.name.length, cursor);
    cursor += 2;
    cursor += names.write(record.name, cursor, record.name.length * 2, 'utf16le');
    bkf.writeUInt32LE(record.beginCp, index * 4);
    bkf.writeUInt16LE(endIndexes.get(record)!, 4 * (count + 1 + index));
    bkf.writeUInt16LE(record.flags, 4 * (count + 1 + index) + 2);
  });
  ends.forEach((record, index) => bkl.writeUInt32LE(record.endCpExclusive, index * 4));
  bkf.writeUInt32LE(sentinel, count * 4);
  bkl.writeUInt32LE(sentinel, count * 4);
  return [names, bkf, bkl];
}
