import { PDFArray, PDFDict, PDFName, PDFNumber, PDFObjectStreamParser, PDFParser, PDFRawStream, PDFRef } from '@cantoo/pdf-lib';
import type { PDFContext, PDFObject } from '@cantoo/pdf-lib';
import { decodePdfSourceName, unusablePdfSource } from './pdf-native-declaration-lex.js';
import { decodedDeclarationStream, exactName, pdfInteger, pdfName, readObject } from './pdf-native-declaration-objects.js';

const maxParserBytes = 64 * 1024 ** 2;
const maxParserObjects = 1_000_000;

type CrossReference = { kind: 'free' } | { kind: 'direct'; offset: number; generation: number }
  | { kind: 'compressed'; stream: number; index: number };

const keywords = Object.fromEntries(['xref', 'trailer', 'obj', 'endobj'].map(word => [word, [...Buffer.from(word)]]));

function verifyGeneration(active: CrossReference, previous?: CrossReference): void {
  if (active.kind !== 'free' && previous?.kind === 'direct' &&
      (active.kind === 'compressed' ? 0 : active.generation) < previous.generation) unusablePdfSource();
}

function predictCrossReferenceRows(bytes: Uint8Array, params: PDFDict, predictor: number, columns: number): Uint8Array {
  const colors = readObject(params, 'Colors');
  const bits = readObject(params, 'BitsPerComponent');
  if (predictor < 10 || predictor > 15 || !columns || pdfInteger(readObject(params, 'Columns') ?? PDFNumber.of(1)) !== columns ||
      colors !== undefined && pdfInteger(colors) !== 1 || bits !== undefined && pdfInteger(bits) !== 8 ||
      bytes.length % (columns + 1) !== 0) unusablePdfSource();
  let output = 0;
  for (let offset = 0; offset < bytes.length;) {
    const filter = bytes[offset++]!;
    if (filter > 4) unusablePdfSource();
    for (let column = 0; column < columns; column++, output++) {
      const left = column ? bytes[output - 1]! : 0;
      const above = output >= columns ? bytes[output - columns]! : 0;
      const diagonal = column && output >= columns ? bytes[output - columns - 1]! : 0;
      const base = filter === 0 ? 0 : filter === 1 ? left : filter === 2 ? above
        : filter === 3 ? (left + above) >>> 1 : paethPredictor(left, above, diagonal);
      bytes[output] = bytes[offset++]! + base;
    }
  }
  return bytes.subarray(0, output);
}

function paethPredictor(left: number, above: number, diagonal: number): number {
  const leftDistance = Math.abs(above - diagonal), aboveDistance = Math.abs(left - diagonal);
  const diagonalDistance = Math.abs(left + above - 2 * diagonal);
  return leftDistance <= aboveDistance && leftDistance <= diagonalDistance ? left
    : aboveDistance <= diagonalDistance ? above : diagonal;
}

class DeclarationParser extends PDFParser {
  private decodedBudget = maxParserBytes;
  private remainingObjects = maxParserObjects;
  private depth = 0;
  private readonly references = new Map<number, CrossReference>();

  constructor(private readonly source: Uint8Array) { super(source); }

  readDocument(): PDFContext {
    if (Buffer.from(this.source.subarray(0, 5)).toString('latin1') !== '%PDF-') unusablePdfSource();
    this.readCrossReferences();
    const compressed = new Map<number, Map<number, number>>();
    for (const [number, entry] of this.references) {
      if (entry.kind === 'direct') {
        const [ref, object] = this.readIndirectObject(entry.offset, PDFRef.of(number, entry.generation));
        this.context.assign(ref, object);
      } else if (entry.kind === 'compressed') {
        let members = compressed.get(entry.stream);
        if (!members) compressed.set(entry.stream, members = new Map());
        if (members.has(entry.index)) unusablePdfSource();
        members.set(entry.index, number);
      }
    }
    for (const [number, members] of compressed) {
      const stream = this.context.lookup(PDFRef.of(number, 0));
      if (!(stream instanceof PDFRawStream) || pdfName(readObject(stream.dict, 'Type')) !== 'ObjStm') unusablePdfSource();
      const count = pdfInteger(readObject(stream.dict, 'N'));
      const first = pdfInteger(readObject(stream.dict, 'First'));
      const decoded = this.decode(stream);
      if (count === undefined || count < 1 || first === undefined || first < 0 || first > decoded.length ||
          count > this.remainingObjects || count > first / 4) unusablePdfSource();
      const dictionary = stream.dict.clone();
      dictionary.delete(PDFName.of('Filter'));
      dictionary.delete(PDFName.of('DecodeParms'));
      new DeclarationObjectStream(PDFRawStream.of(dictionary, decoded), depth => this.countObject(depth))
        .read(count, first, decoded.length, members);
    }
    return this.context;
  }

  override parseObject(ref?: PDFRef): PDFObject {
    try {
      this.depth++;
      this.countObject(this.depth);
      return super.parseObject(ref);
    } finally {
      this.depth--;
    }
  }

  protected override parseName(): PDFName {
    const start = this.bytes.offset();
    const parsed = super.parseName();
    return restoreSourceName(this.bytes.slice(start + 1, this.bytes.offset()), parsed);
  }

  private countObject(depth: number): void {
    if (--this.remainingObjects < 0 || depth > 128) unusablePdfSource();
  }

  private decode(stream: PDFRawStream, predict?: (bytes: Uint8Array, params: PDFDict, predictor: number) => Uint8Array): Uint8Array {
    const decoded = decodedDeclarationStream(stream, this.decodedBudget, predict);
    this.decodedBudget -= decoded.length;
    return decoded;
  }

  private keyword(word: string): boolean {
    if (!this.matchKeyword(keywords[word]!)) return false;
    const next = this.bytes.peek();
    if (!this.bytes.done() && !/^[\x00\t\n\f\r ()<>\[\]{}/%]$/.test(String.fromCharCode(next))) unusablePdfSource();
    return true;
  }

  private seek(offset: number): void {
    if (!Number.isSafeInteger(offset) || offset < 0 || offset >= this.source.length) unusablePdfSource();
    this.bytes.moveTo(offset);
  }

  private integer(limit = Number.MAX_SAFE_INTEGER): number {
    const value = this.parseRawInt();
    if (!Number.isSafeInteger(value) || value > limit) unusablePdfSource();
    return value;
  }

  private readIndirectObject(offset: number, expected?: PDFRef): [PDFRef, PDFObject] {
    this.seek(offset);
    const number = this.integer(maxParserObjects);
    this.skipWhitespaceAndComments();
    const generation = this.integer(65_535);
    this.skipWhitespaceAndComments();
    if (!number || !this.keyword('obj')) unusablePdfSource();
    const ref = PDFRef.of(number, generation);
    if (expected && expected !== ref) unusablePdfSource();
    const object = this.parseObject(ref);
    this.skipWhitespaceAndComments();
    if (!this.keyword('endobj')) unusablePdfSource();
    return [ref, object];
  }

  private readCrossReferences(): void {
    const tail = Buffer.from(this.source.subarray(-4096)).toString('latin1');
    const end = /[\r\n]startxref[\t \r\n]+([0-9]+)[\t \r\n]+%%EOF[\x00\t\n\f\r ]*$/.exec(tail);
    if (!end) unusablePdfSource();
    const visited = new Set<number>();
    const visit = (offset: number) => {
      if (visited.has(offset) || visited.size >= 128) unusablePdfSource();
      visited.add(offset);
      this.seek(offset);
    };
    let offset: number | undefined = Number(end[1]);
    while (offset !== undefined) {
      visit(offset);
      const isTable = this.keyword('xref');
      const { entries, add } = this.crossReferenceEntries();
      const trailer = isTable ? this.readCrossReferenceTable(add) : this.readCrossReferenceStream(offset, add);
      if (readObject(trailer, 'Encrypt')) unusablePdfSource();
      const previous = readObject(trailer, 'Prev');
      const supplement = readObject(trailer, 'XRefStm');
      if (supplement !== undefined) {
        const streamOffset = pdfInteger(supplement);
        if (!isTable || streamOffset === undefined) unusablePdfSource();
        visit(streamOffset);
        const streamEntries = this.crossReferenceEntries();
        const streamTrailer = this.readCrossReferenceStream(streamOffset, streamEntries.add);
        const streamRoot = readObject(streamTrailer, 'Root');
        const streamPrevious = readObject(streamTrailer, 'Prev');
        if (readObject(streamTrailer, 'Encrypt') || readObject(streamTrailer, 'XRefStm') ||
            streamRoot !== undefined && streamRoot !== readObject(trailer, 'Root') ||
            streamPrevious !== undefined && pdfInteger(streamPrevious) !== pdfInteger(previous)) unusablePdfSource();
        for (const [number, entry] of streamEntries.entries) {
          verifyGeneration(entry, entries.get(number));
          entries.set(number, entry);
        }
      }
      this.context.trailerInfo.Root ??= readObject(trailer, 'Root');
      for (const [number, entry] of entries) {
        const active = this.references.get(number);
        if (active) verifyGeneration(active, entry);
        else this.references.set(number, entry);
      }
      offset = pdfInteger(previous);
      if (previous !== undefined && offset === undefined) unusablePdfSource();
    }
    if (!(this.context.trailerInfo.Root instanceof PDFRef)) unusablePdfSource();
  }

  private crossReferenceEntries() {
    const entries = new Map<number, CrossReference>();
    const add = (number: number, entry: CrossReference) => {
      this.countObject(0);
      if (entry.kind === 'direct' && entry.offset === 0) entry = { kind: 'free' };
      if (entries.has(number) || number === 0 && entry.kind !== 'free') unusablePdfSource();
      entries.set(number, entry);
    };
    return { entries, add };
  }

  private readCrossReferenceTable(add: (number: number, entry: CrossReference) => void): PDFDict {
    this.skipWhitespaceAndComments();
    while (!this.keyword('trailer')) {
      const start = this.integer(maxParserObjects);
      this.skipWhitespaceAndComments();
      const count = this.integer(maxParserObjects - start);
      this.skipWhitespaceAndComments();
      if (count > this.remainingObjects) unusablePdfSource();
      for (let number = start; number < start + count; number++) {
        const offset = this.bytes.offset();
        const row = Buffer.from(this.source.subarray(offset, offset + 20)).toString('latin1');
        const fields = /^(\d{10}) (\d{5}) ([nf])(?: [\r\n]|\r\n)$/.exec(row);
        if (!fields) unusablePdfSource();
        const generation = Number(fields[2]);
        if (generation > 65_535) unusablePdfSource();
        const entry: CrossReference = fields[3] === 'n' ? { kind: 'direct', offset: Number(fields[1]), generation }
          : { kind: 'free' };
        add(number, entry);
        this.bytes.moveTo(offset + 20);
      }
      this.skipWhitespaceAndComments();
    }
    const trailer = this.parseObject();
    if (!(trailer instanceof PDFDict)) unusablePdfSource();
    return trailer;
  }

  private readCrossReferenceStream(offset: number, add: (number: number, entry: CrossReference) => void): PDFDict {
    const [, stream] = this.readIndirectObject(offset);
    if (!(stream instanceof PDFRawStream) || pdfName(readObject(stream.dict, 'Type')) !== 'XRef') unusablePdfSource();
    const dictionary = stream.dict;
    if (pdfInteger(readObject(dictionary, 'Length')) !== stream.getContentsSize()) unusablePdfSource();
    const width = readObject(dictionary, 'W');
    const index = readObject(dictionary, 'Index');
    const size = pdfInteger(readObject(dictionary, 'Size'));
    if (!(width instanceof PDFArray) || width.size() !== 3 || size === undefined || size < 1 || size > maxParserObjects ||
        index !== undefined && !(index instanceof PDFArray)) unusablePdfSource();
    const widths = [0, 1, 2].map(i => pdfInteger(width.get(i)) ?? -1);
    if (widths.some(value => value < 0 || value > 8)) unusablePdfSource();
    const ranges = index instanceof PDFArray ? index.asArray().map(item => pdfInteger(item) ?? -1) : [0, size];
    if (ranges.length % 2 !== 0 || ranges.length > maxParserObjects) unusablePdfSource();
    const rowWidth = widths.reduce((sum, value) => sum + value, 0);
    const decoded = this.decode(stream, (bytes, params, predictor) => predictCrossReferenceRows(bytes, params, predictor, rowWidth));
    let position = 0;
    const read = (bytes: number) => {
      let value = 0;
      for (let end = position + bytes; position < end; position++) value = value * 256 + decoded[position]!;
      if (value > 0xffff_ffff) unusablePdfSource();
      return value;
    };
    for (let i = 0; i < ranges.length; i += 2) {
      const start = ranges[i]!, count = ranges[i + 1]!;
      if (start < 0 || count < 0 || start + count > size || count > this.remainingObjects ||
          position + count * rowWidth > decoded.length) unusablePdfSource();
      for (let number = start; number < start + count; number++) {
        const kind = widths[0] ? read(widths[0]) : 1;
        const field = read(widths[1]!), generationOrIndex = read(widths[2]!);
        if (kind === 0 && generationOrIndex <= 65_535) add(number, { kind: 'free' });
        else if (kind === 1 && generationOrIndex <= 65_535) add(number, { kind: 'direct', offset: field, generation: generationOrIndex });
        else if (kind === 2) add(number, { kind: 'compressed', stream: field, index: generationOrIndex });
        else unusablePdfSource();
      }
    }
    if (position !== decoded.length) unusablePdfSource();
    return dictionary;
  }
}

function restoreSourceName(raw: Uint8Array, parsed: PDFName): PDFName {
  if (!raw.includes(35)) return parsed;
  return exactName(decodePdfSourceName(Buffer.from(raw).toString('latin1')));
}

class DeclarationObjectStream extends PDFObjectStreamParser {
  private depth = 0;

  constructor(stream: PDFRawStream, private readonly countObject: (depth: number) => void) { super(stream); }

  read(count: number, first: number, length: number, members: ReadonlyMap<number, number>): void {
    if ([...members.keys()].some(index => index >= count)) unusablePdfSource();
    const offsets = new Set<number>();
    const objects = new Set<number>();
    const selected = new Map<number, PDFRef>();
    for (let i = 0; i < count; i++) {
      this.skipWhitespaceAndComments();
      const object = this.parseRawInt();
      this.skipWhitespaceAndComments();
      const offset = this.parseRawInt();
      if (!Number.isSafeInteger(object) || object < 1 || this.bytes.offset() > first ||
          !Number.isSafeInteger(offset) || offset < 0 || first + offset >= length ||
          offsets.has(offset) || objects.has(object)) unusablePdfSource();
      objects.add(object);
      offsets.add(offset);
      if (members.has(i)) {
        if (members.get(i) !== object) unusablePdfSource();
        selected.set(offset, PDFRef.of(object, 0));
      }
    }
    for (const [offset, ref] of selected) {
      this.bytes.moveTo(first + offset);
      this.context.assign(ref, this.parseObject());
    }
  }

  protected override parseName(): PDFName {
    const start = this.bytes.offset();
    const parsed = super.parseName();
    return restoreSourceName(this.bytes.slice(start + 1, this.bytes.offset()), parsed);
  }

  override parseObject(): PDFObject {
    try {
      this.countObject(++this.depth);
      const object = super.parseObject();
      if (object instanceof PDFRawStream) unusablePdfSource();
      return object;
    } finally {
      this.depth--;
    }
  }
}

export async function parsePdfDeclarationObjects(bytes: Uint8Array): Promise<PDFContext> {
  return new DeclarationParser(bytes).readDocument();
}
