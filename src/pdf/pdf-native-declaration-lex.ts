import { inflateSync } from 'node:zlib';

export interface PdfByteString {
  bytes: Uint8Array;
  range: { start: number; end: number };
}

export type PdfContentToken =
  | { kind: 'string'; value: PdfByteString }
  | { kind: 'name'; value: string }
  | { kind: 'operator'; value: string }
  | { kind: 'number'; value: number }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'null' }
  | { kind: 'array'; value: PdfContentToken[] }
  | { kind: 'dictionary'; value: Map<string, PdfContentToken> };

const maximumDepth = 256;
const maximumTokens = 1_000_000;
const inlineInflateLimit = 64 * 1024 ** 2;
const whitespace = (byte: number | undefined) => byte === 0 || byte === 9 || byte === 10 || byte === 12 || byte === 13 || byte === 32;
const delimiter = (byte: number) => byte === 40 || byte === 41 || byte === 60 || byte === 62 || byte === 91 ||
  byte === 93 || byte === 123 || byte === 125 || byte === 47 || byte === 37;
const boundary = (byte: number | undefined) => byte === undefined || whitespace(byte) || delimiter(byte);
const hexValue = (byte: number) => byte >= 48 && byte <= 57 ? byte - 48
  : (byte | 32) >= 97 && (byte | 32) <= 102 ? (byte | 32) - 87 : -1;

export class PdfSourceSyntaxError extends Error {}
export function unusablePdfSource(): never { throw new PdfSourceSyntaxError('Unsupported or malformed PDF declaration source'); }

export function decodePdfSourceName(raw: string): string {
  if (/#(?![\da-fA-F]{2})/u.test(raw)) unusablePdfSource();
  return raw.replace(/#([\da-fA-F]{2})/g, (_, digits: string) => String.fromCharCode(Number.parseInt(digits, 16)));
}

function hexString(bytes: Uint8Array, start: number): PdfByteString {
  const end = bytes.indexOf(62, start + 1);
  if (end < 0) unusablePdfSource();
  const output = new Uint8Array(Math.ceil((end - start - 1) / 2));
  let high = -1, length = 0;
  for (let position = start + 1; position < bytes.length; position++) {
    const byte = bytes[position]!;
    if (byte === 62) {
      if (high >= 0) output[length++] = high << 4;
      return { bytes: output.subarray(0, length), range: { start, end: position + 1 } };
    }
    if (whitespace(byte)) continue;
    const nibble = hexValue(byte);
    if (nibble < 0) unusablePdfSource();
    if (high < 0) {
      high = nibble;
    } else {
      output[length++] = (high << 4) | nibble;
      high = -1;
    }
  }
  return unusablePdfSource();
}

const escapes = new Map([[110, 10], [114, 13], [116, 9], [98, 8], [102, 12]]);
const isOctal = (byte: number | undefined) => byte !== undefined && byte >= 48 && byte <= 55;

function literalString(bytes: Uint8Array, start: number): PdfByteString {
  let output = new Uint8Array(Math.min(256, bytes.length - start));
  let depth = 1, length = 0;
  for (let position = start + 1; position < bytes.length; position++) {
    let byte = bytes[position]!;
    if (byte === 40) depth++;
    if (byte === 41 && --depth === 0) {
      return { bytes: output.slice(0, length), range: { start, end: position + 1 } };
    }
    if (byte === 13) {
      if (bytes[position + 1] === 10) position++;
      byte = 10;
    } else if (byte === 92) {
      byte = bytes[++position]!;
      if (byte === undefined) unusablePdfSource();
      if (byte === 10 || byte === 13) {
        if (byte === 13 && bytes[position + 1] === 10) position++;
        continue;
      }
      if (isOctal(byte)) {
        byte -= 48;
        for (let digits = 1; digits < 3 && isOctal(bytes[position + 1]); digits++) {
          byte = (byte << 3) + bytes[++position]! - 48;
        }
      } else {
        byte = escapes.get(byte) ?? byte;
      }
    }
    if (length === output.length) {
      const grown = new Uint8Array(Math.min(output.length * 2, bytes.length - start));
      grown.set(output);
      output = grown;
    }
    output[length++] = byte;
  }
  return unusablePdfSource();
}

export function readPdfByteString(bytes: Uint8Array, start: number): PdfByteString | undefined {
  if (bytes[start] === 40) return literalString(bytes, start);
  if (bytes[start] === 60 && bytes[start + 1] !== 60) return hexString(bytes, start);
}

export class PdfContentLexer {
  private readonly bytes: Buffer;
  private remaining = maximumTokens;
  position = 0;

  constructor(bytes: Uint8Array) {
    this.bytes = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  read(depth = 0): PdfContentToken | undefined {
    this.skipSpace();
    const byte = this.bytes[this.position];
    if (byte === undefined) return;
    if (--this.remaining < 0 || depth > maximumDepth) unusablePdfSource();
    const string = readPdfByteString(this.bytes, this.position);
    if (string) {
      this.position = string.range.end;
      return { kind: 'string', value: string };
    }
    if (byte === 47) return { kind: 'name', value: this.readName() };
    if (byte === 91) return { kind: 'array', value: this.readArray(depth + 1) };
    if (byte === 60 && this.bytes[this.position + 1] === 60) {
      return { kind: 'dictionary', value: this.readDictionary(depth + 1) };
    }
    const raw = this.readWord();
    if (raw === 'true' || raw === 'false') return { kind: 'boolean', value: raw === 'true' };
    if (raw === 'null') return { kind: 'null' };
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(raw)) {
      const value = Number(raw);
      if (!Number.isFinite(value)) unusablePdfSource();
      return { kind: 'number', value };
    }
    return { kind: 'operator', value: raw };
  }

  skipSpace(): void {
    while (this.position < this.bytes.length) {
      const byte = this.bytes[this.position];
      if (whitespace(byte)) {
        this.position++;
      } else if (byte === 37) {
        while (this.position < this.bytes.length && this.bytes[this.position] !== 10 && this.bytes[this.position] !== 13) this.position++;
      } else {
        break;
      }
    }
  }

  skipInlineImage(): void {
    const dictionary = new Map<string, PdfContentToken>();
    for (;;) {
      const token = this.read();
      if (token?.kind === 'operator' && token.value === 'ID') break;
      if (token?.kind !== 'name' || dictionary.has(token.value)) unusablePdfSource();
      const value = this.read();
      if (!value || value.kind === 'operator') unusablePdfSource();
      dictionary.set(token.value, value);
    }
    if (!whitespace(this.bytes[this.position])) unusablePdfSource();
    if (this.bytes[this.position++] === 13 && this.bytes[this.position] === 10) this.position++;
    const filter = dictionary.get('Filter') ?? dictionary.get('F');
    const firstFilter = filter?.kind === 'array' ? filter.value[0] : filter;
    if (firstFilter?.kind === 'name') {
      this.position = this.inlineImageEnd(firstFilter.value);
    } else if (!filter) {
      const length = inlineImageByteLength(dictionary);
      if (length === undefined) unusablePdfSource();
      this.position += length;
    } else {
      unusablePdfSource();
    }
    if (!whitespace(this.bytes[this.position])) unusablePdfSource();
    this.skipSpace();
    if (this.readWord() !== 'EI') unusablePdfSource();
  }

  private inlineImageEnd(filter: string): number {
    if (filter === 'FlateDecode' || filter === 'Fl') {
      const { engine } = inflateSync(this.bytes.subarray(this.position), {
        info: true, maxOutputLength: inlineInflateLimit,
      }) as unknown as { engine: { bytesWritten: number } };
      return this.position + engine.bytesWritten;
    }
    const marker = filter === 'ASCIIHexDecode' || filter === 'AHx' ? '>'
      : filter === 'ASCII85Decode' || filter === 'A85' ? '~>' : undefined;
    if (marker) {
      const offset = this.bytes.indexOf(marker, this.position, 'ascii');
      if (offset >= this.position) return offset + marker.length;
    }
    return unusablePdfSource();
  }

  private readWord(): string {
    const start = this.position;
    while (!boundary(this.bytes[this.position])) this.position++;
    if (start === this.position) unusablePdfSource();
    return this.bytes.toString('latin1', start, this.position);
  }

  private readName(): string {
    const start = ++this.position;
    while (!boundary(this.bytes[this.position])) this.position++;
    return decodePdfSourceName(this.bytes.toString('latin1', start, this.position));
  }

  private readArray(depth: number): PdfContentToken[] {
    this.position++;
    const entries: PdfContentToken[] = [];
    for (;;) {
      this.skipSpace();
      if (this.bytes[this.position] === 93) {
        this.position++;
        return entries;
      }
      const entry = this.read(depth);
      if (!entry || entry.kind === 'operator') unusablePdfSource();
      entries.push(entry);
    }
  }

  private readDictionary(depth: number): Map<string, PdfContentToken> {
    this.position += 2;
    const entries = new Map<string, PdfContentToken>();
    for (;;) {
      this.skipSpace();
      if (this.bytes[this.position] === 62 && this.bytes[this.position + 1] === 62) {
        this.position += 2;
        return entries;
      }
      const name = this.read(depth);
      if (name?.kind !== 'name' || entries.has(name.value)) unusablePdfSource();
      const value = this.read(depth);
      if (!value || value.kind === 'operator') unusablePdfSource();
      entries.set(name.value, value);
    }
  }
}

function inlineImageByteLength(dictionary: Map<string, PdfContentToken>): number | undefined {
  const width = dictionary.get('Width') ?? dictionary.get('W');
  const height = dictionary.get('Height') ?? dictionary.get('H');
  const mask = dictionary.get('ImageMask') ?? dictionary.get('IM');
  const bits = dictionary.get('BitsPerComponent') ?? dictionary.get('BPC');
  const color = dictionary.get('ColorSpace') ?? dictionary.get('CS');
  if (width?.kind !== 'number' || height?.kind !== 'number' || !Number.isSafeInteger(width.value) ||
      !Number.isSafeInteger(height.value) || width.value <= 0 || height.value <= 0) return;
  const stencil = mask?.kind === 'boolean' && mask.value;
  const depth = stencil ? 1 : bits?.kind === 'number' ? bits.value : 0;
  if (![1, 2, 4, 8, 16].includes(depth)) return;
  const name = color?.kind === 'name' ? color.value : undefined;
  const components = stencil || name === 'G' || name === 'DeviceGray' ? 1
    : name === 'RGB' || name === 'DeviceRGB' ? 3 : name === 'CMYK' || name === 'DeviceCMYK' ? 4 : 0;
  if (!components) return;
  const length = Math.ceil(width.value * components * depth / 8) * height.value;
  if (Number.isSafeInteger(length)) return length;
}
