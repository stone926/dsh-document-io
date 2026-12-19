import { DocumentError } from '../errors.js';

const DOC_COMPRESSED_CP1252 = new Map<number, number>([
  [0x82, 0x201a], [0x83, 0x0192], [0x84, 0x201e], [0x85, 0x2026], [0x86, 0x2020], [0x87, 0x2021],
  [0x88, 0x02c6], [0x89, 0x2030], [0x8a, 0x0160], [0x8b, 0x2039], [0x8c, 0x0152],
  [0x91, 0x2018], [0x92, 0x2019], [0x93, 0x201c], [0x94, 0x201d], [0x95, 0x2022], [0x96, 0x2013],
  [0x97, 0x2014], [0x98, 0x02dc], [0x99, 0x2122], [0x9a, 0x0161], [0x9b, 0x203a], [0x9c, 0x0153],
  [0x9f, 0x0178],
]);

export function decodeDocCompressedByte(byte: number): number | undefined {
  if (byte < 0x80 || byte >= 0xa0) return byte;
  return DOC_COMPRESSED_CP1252.get(byte);
}

export interface DocTextPiece {
  index: number; cpStart: number; cpEnd: number; offset: number; byteLength: number;
  compressed: boolean; width: 1 | 2;
}

const storyNames = ['body', 'footnotes', 'headers', 'reserved', 'annotations', 'endnotes', 'textboxes', 'headerTextboxes'] as const;

export interface DocTextPieces {
  version: number;
  extensionVariant?: { pairs: number; newWords: number };
  pieces: DocTextPiece[];
  mainChars: number;
  totalChars: number;
  storyLengths: Record<typeof storyNames[number], number>;
  clx: { offset: number; byteLength: number };
}

export interface DocTextLimits {
  maxWordTextPieces?: number;
  maxWordTextCharacters?: number;
}

export class DocBinaryTextError extends Error {
  constructor(message: string, readonly offset = 0, readonly stream = 'WordDocument') {
    super(message);
    this.name = 'BinaryTextError';
  }
}

const versions = new Map([[0xc1, [93, 0]], [0xd9, [108, 2]], [0x101, [136, 2]], [0x10c, [164, 2]], [0x112, [183, 5]]]);

export const DOC_FIB_PAIRS = 154;

export function readDocPieces(document: Buffer, table: Buffer, config: DocTextLimits = {}): DocTextPieces {
  function requireRange(data: Buffer, offset: number, length: number, stream = 'WordDocument', base = 0): void {
    if (offset < 0 || length < 0 || offset + length > data.length) {
      throw new DocBinaryTextError('Word text structure is truncated or outside its stream.', base + offset, stream);
    }
  }

  requireRange(document, 0, 34);
  if (document.readUInt16LE() !== 0xa5ec) throw new DocBinaryTextError('Word FIB signature is invalid.');
  let version = document.readUInt16LE(2);
  if (!versions.has(version)) throw new DocBinaryTextError(`Word FIB version 0x${version.toString(16)} has no verified text-piece decoder.`, 2);
  if (document.readUInt16LE(32) !== 14) throw new DocBinaryTextError('Word FIB word-array length is invalid.', 32);
  requireRange(document, 62, 2);
  if (document.readUInt16LE(62) !== 22) throw new DocBinaryTextError('Word FIB long-array length is invalid.', 62);
  requireRange(document, 64, DOC_FIB_PAIRS - 64);
  const storyLengths = {} as DocTextPieces['storyLengths'];
  storyNames.forEach((name, index) => { storyLengths[name] = document.readUInt32LE(76 + index * 4); });
  const mainChars = storyLengths.body;
  const pairs = document.readUInt16LE(DOC_FIB_PAIRS - 2);
  requireRange(document, DOC_FIB_PAIRS, pairs * 8 + 2);
  const extension = DOC_FIB_PAIRS + pairs * 8;
  const newWords = document.readUInt16LE(extension);
  requireRange(document, extension + 2, newWords * 2);
  if (newWords) version = document.readUInt16LE(extension + 2);
  const shape = versions.get(version);
  // Some writers keep the 2007 pair table while serializing a different
  // trailing extension. These files share the exact Word 97 prefix, including
  // the CLX and formatting offsets. Only read the proven common fields.
  const variant = pairs === 183 && document.readUInt16LE(2) === 0xc1 &&
    (version === 0x112 && newWords === 2 || version === 0x10c && newWords === 7);
  if (!shape || !variant && (pairs !== shape[0] || newWords !== shape[1])) {
    throw new DocBinaryTextError('Word FIB version and extension lengths do not agree.', extension);
  }

  const start = document.readUInt32LE(DOC_FIB_PAIRS + 33 * 8);
  const size = document.readUInt32LE(DOC_FIB_PAIRS + 33 * 8 + 4);
  requireRange(table, start, size, 'Table');
  const clx = table.subarray(start, start + size);
  let cursor = 0;
  while (clx[cursor] === 1) {
    requireRange(clx, cursor, 3, 'Table', start);
    const length = clx.readUInt16LE(cursor + 1);
    requireRange(clx, cursor + 3, length, 'Table', start);
    cursor += 3 + length;
  }
  requireRange(clx, cursor, 5, 'Table', start);
  if (clx[cursor] !== 2) throw new DocBinaryTextError('Word CLX piece-table record is missing.', start + cursor, 'Table');
  const length = clx.readUInt32LE(cursor + 1);
  cursor += 5;
  if (length < 4 || (length - 4) % 12 || cursor + length !== clx.length) {
    throw new DocBinaryTextError('Word text-piece table length is invalid.', start + cursor, 'Table');
  }
  const count = (length - 4) / 12;
  if (count > (config.maxWordTextPieces ?? 1_000_000)) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word text-piece count exceeds its budget.');
  }
  const cpAt = (index: number) => clx.readUInt32LE(cursor + index * 4);
  const totalChars = cpAt(count);
  let previous = cpAt(0);
  const invalidPositions = () => new DocBinaryTextError('Word text-piece character positions or main-story length are invalid.', start + cursor, 'Table');
  if (previous !== 0 || mainChars > totalChars) throw invalidPositions();
  for (let index = 1; index <= count; index++) {
    const cp = cpAt(index);
    if (cp <= previous) throw invalidPositions();
    previous = cp;
  }
  if (totalChars > (config.maxWordTextCharacters ?? 32 * 1024 ** 2)) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word text characters exceed their budget.');
  }
  const pieces: DocTextPiece[] = [], descriptors = cursor + (count + 1) * 4;
  for (let index = 0; index < count; index++) {
    const descriptor = descriptors + index * 8 + 2;
    const fc = clx.readUInt32LE(descriptor);
    if (fc & 0x80000000) {
      throw new DocBinaryTextError('Word text-piece offset has an unsupported reserved flag.', start + descriptor, 'Table');
    }
    const compressed = Boolean(fc & 0x40000000);
    let offset = fc & 0x3fffffff;
    if (compressed) {
      if (offset % 2) throw new DocBinaryTextError('Word compressed text-piece offset is invalid.', start + descriptor, 'Table');
      offset /= 2;
    }
    const width = compressed ? 1 : 2, cpStart = cpAt(index), cpEnd = cpAt(index + 1);
    const byteLength = (cpEnd - cpStart) * width;
    requireRange(document, offset, byteLength);
    pieces.push({ index, cpStart, cpEnd, offset, byteLength, compressed, width });
  }
  return { version, ...(variant && { extensionVariant: { pairs, newWords } }), pieces, mainChars, totalChars, storyLengths, clx: { offset: start, byteLength: size } };
}
