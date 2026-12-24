import { StringDecoder } from 'node:string_decoder';
import { createHash } from 'node:crypto';
import { promisify } from 'node:util';
import { deflateRaw, deflateRawSync, inflateRawSync } from 'node:zlib';
import { readPackedRange, type PackedRange } from '../artifact-packs.js';
import { boundedTasks, FILE_TASKS } from '../bounded-tasks.js';
import { aborted } from '../errors.js';
import { checkedExportBytes } from '../export-options.js';
import { numberedLineBytes } from '../reading-facts.js';
import { fail, linePieces } from '../resource-projection-utils.js';
import type { ResourceRegistry } from '../resource-registry.js';
import type { ResourceState } from '../resource-types.js';

const compress = promisify(deflateRaw);
const CHUNK_BYTES = 128 * 1024;
const PACK_BYTES = 2 * 1024 * 1024;
const PENDING_PACK_BYTES = FILE_TASKS * PACK_BYTES;
const PACK_SUFFIX = 'ebjson';
const INITIAL_CHUNK_BYTES = 4 * 1024;
const CHECKPOINT_LINES = 128;
const LINE_BATCH = CHECKPOINT_LINES * 8;
export const EVIDENCE_BATCH_CHARS = 16 * 1024;

export interface EvidenceBytes {
  size: number;
  compactSize: number;
  chunks: PackedRange[];
}

export type EvidenceRange = [start: number, end: number];

export interface EvidenceLines {
  total: number;
  textBytes: number;
  end: number;
  checkpoints: number[];
}

export type EvidenceWindow = { offset: number; limit: number; maxBytes?: number };

export function evidenceLines(): EvidenceLines {
  return { total: 0, textBytes: 0, end: 0, checkpoints: [] };
}

function indexShortLine(index: EvidenceLines, bytes: number, offset: number) {
  index.textBytes += bytes + 1;
  if (index.total++ % CHECKPOINT_LINES === 0) index.checkpoints.push(offset);
}

function indexLine(index: EvidenceLines, line: string, bytes: number, width: number, offset: number, indent = 0) {
  if (line.length <= width) {
    indexShortLine(index, bytes, offset);
    return;
  }
  index.textBytes += bytes + 1;
  let measuredStart = 0, measuredOffset = offset + indent;
  for (const { start, prefix } of linePieces(line, width)) {
    if (start) index.textBytes += prefix.length + 1;
    if (index.total++ % CHECKPOINT_LINES !== 0) continue;
    if (!start) {
      index.checkpoints.push(offset);
      continue;
    }
    measuredOffset += Buffer.byteLength(line.slice(measuredStart, start));
    measuredStart = start;
    index.checkpoints.push(-measuredOffset - 1);
  }
}

function layoutBytes(line: string, start = 0, end = line.length): number {
  let indent = start;
  while (line.charCodeAt(indent) === 32) indent++;
  if (line.charCodeAt(indent) !== 34) return indent - start;
  for (let quote = line.indexOf('"', indent + 1); quote !== -1 && quote < end; quote = line.indexOf('"', quote + 1)) {
    let backslashes = 0;
    for (let index = quote - 1; line.charCodeAt(index) === 92; index--) backslashes++;
    if (backslashes % 2 === 0) return indent - start + (line.startsWith(': ', quote + 1) ? 1 : 0);
  }
  return indent - start;
}

export class EvidenceWriter {
  readonly lines = evidenceLines();
  offset = 0;
  compactSize = 0;
  private bytes = Buffer.allocUnsafe(INITIAL_CHUNK_BYTES);
  private used = 0;

  constructor(readonly width: number, readonly maxBytes: number) {}

  private reserve(size: number) {
    const required = Math.min(this.used + size, CHUNK_BYTES);
    if (required <= this.bytes.length) return;
    const next = Buffer.allocUnsafe(Math.min(CHUNK_BYTES, Math.max(required, this.bytes.length * 2)));
    this.bytes.copy(next, 0, 0, this.used);
    this.bytes = next;
  }

  private *append(bytes: Buffer): Generator<Buffer> {
    this.reserve(bytes.length);
    for (let offset = 0; offset < bytes.length;) {
      const copied = bytes.copy(this.bytes, this.used, offset, offset + CHUNK_BYTES - this.used);
      offset += copied;
      this.used += copied;
      if (this.used === CHUNK_BYTES) {
        yield this.bytes;
        this.bytes = Buffer.allocUnsafe(CHUNK_BYTES);
        this.used = 0;
      }
    }
  }

  *rows(text: string, alternate?: { lines: EvidenceLines; indent: number; lastComma: boolean }): Generator<Buffer> {
    if (text.length > EVIDENCE_BATCH_CHARS || !text.endsWith('\n')) fail('INVALID_OUTPUT', 'Invalid ebook evidence row batch.');
    const bytes = Buffer.from(text);
    for (let start = 0, charStart = 0; start < bytes.length;) {
      const end = bytes.indexOf(10, start), charEnd = text.indexOf('\n', charStart);
      const size = end - start, offset = this.offset + start;
      if (size <= this.width) indexShortLine(this.lines, size, offset);
      else indexLine(this.lines, text.slice(charStart, charEnd), size, this.width, offset);
      if (alternate) {
        const { lines, indent } = alternate;
        const trailing = Number(alternate.lastComma && end + 1 === bytes.length);
        const alternateSize = size - indent - trailing;
        if (alternateSize <= this.width) indexShortLine(lines, alternateSize, offset);
        else indexLine(lines, text.slice(charStart + indent, charEnd - trailing), alternateSize, this.width, offset, indent);
      }
      this.compactSize += size - layoutBytes(text, charStart, charEnd);
      start = end + 1;
      charStart = charEnd + 1;
    }
    if (this.compactSize > this.maxBytes) fail('TOO_LARGE', 'Resource artifact exceeds its budget.');
    this.offset += bytes.length;
    yield* this.append(bytes);
  }

  *line(line: string, alternate?: { lines: EvidenceLines; text: string; indent: number }): Generator<Buffer> {
    const size = Buffer.byteLength(line);
    indexLine(this.lines, line, size, this.width, this.offset);
    if (alternate) indexLine(alternate.lines, alternate.text, Buffer.byteLength(alternate.text), this.width, this.offset, alternate.indent);
    this.compactSize += size - layoutBytes(line);
    if (this.compactSize > this.maxBytes) fail('TOO_LARGE', 'Resource artifact exceeds its budget.');
    this.offset += size + 1;
    this.reserve(size + 1);
    if (size < CHUNK_BYTES - this.used - 1) {
      this.bytes.write(line, this.used, size, 'utf8');
      this.used += size;
      this.bytes[this.used++] = 10;
      return;
    }
    for (let start = 0; start < line.length;) {
      let end = Math.min(start + 16 * 1024, line.length);
      const next = line.charCodeAt(end);
      if (next >= 0xdc00 && next <= 0xdfff && line.charCodeAt(end - 1) >= 0xd800 && line.charCodeAt(end - 1) <= 0xdbff) end--;
      yield* this.append(Buffer.from(line.slice(start, end)));
      start = end;
    }
    this.bytes[this.used++] = 10;
    if (this.used === CHUNK_BYTES) {
      yield this.bytes;
      this.bytes = Buffer.allocUnsafe(CHUNK_BYTES);
      this.used = 0;
    }
  }

  lastChunk(): Buffer {
    this.lines.end = this.offset - 1;
    return this.bytes.subarray(0, this.used);
  }
}

export async function storeEvidence(
  registry: ResourceRegistry, state: ResourceState, maxBytes: number,
  serialize: (writer: EvidenceWriter) => Iterable<Buffer>, signal?: AbortSignal,
  fileTasks = FILE_TASKS, expandedLimit = maxBytes,
): Promise<{ bytes: EvidenceBytes; lines: EvidenceLines }> {
  const writer = new EvidenceWriter(state.recipe.lineWidth, expandedLimit);
  let storedBytes = 0;
  const chunks: PackedRange[] = [];
  const packLimit = Math.min(PACK_BYTES, registry.maxBytes);
  const pending = Math.min(fileTasks, Math.max(1, Math.floor(PENDING_PACK_BYTES / packLimit)));
  await boundedTasks(pending, async start => {
    let pack: Buffer[] = [], size = 0;
    const flush = async () => {
      if (!pack.length) return;
      const records = chunks.slice(-pack.length);
      const bytes = pack.length === 1 ? pack[0]! : Buffer.concat(pack, size);
      pack = [];
      size = 0;
      await start(async () => {
        aborted(signal);
        const file = await registry.putBytes(state, bytes, PACK_SUFFIX);
        for (const record of records) record.file = file;
      });
    };
    const save = async (compressed: Buffer) => {
      aborted(signal);
      storedBytes += compressed.length;
      if (storedBytes > maxBytes || compressed.length > packLimit) fail('TOO_LARGE', 'Resource artifact exceeds its budget.');
      if (size + compressed.length > packLimit) await flush();
      chunks.push({ file: '', offset: size, bytes: compressed.length, sha256: createHash('sha256').update(compressed).digest('hex') });
      pack.push(compressed);
      size += compressed.length;
    };
    // Compress complete frames in parallel, but assign ranges in serialization order.
    const batch: Promise<Buffer>[] = [];
    const drain = async () => {
      const frames = await Promise.all(batch);
      batch.length = 0;
      for (const frame of frames) await save(frame);
    };
    try {
      for (const bytes of serialize(writer)) {
        aborted(signal);
        batch.push(compress(bytes, { level: 1 }));
        if (batch.length === pending) await drain();
      }
      if (batch.length) await drain();
    } finally {
      if (batch.length) await Promise.allSettled(batch);
    }
    const tail = writer.lastChunk();
    if (tail.length) await save(deflateRawSync(tail, { level: 1 }));
    await flush();
  });
  aborted(signal);
  return { bytes: { size: writer.offset, compactSize: writer.compactSize, chunks }, lines: writer.lines };
}

function position(checkpoint: number | undefined): number {
  if (checkpoint === undefined || !Number.isSafeInteger(checkpoint)) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an invalid line checkpoint.');
  return checkpoint < 0 ? -checkpoint - 1 : checkpoint;
}

async function* formattedRows(input: AsyncIterable<Buffer>, width: number, indent: number, continued: boolean): AsyncGenerator<string> {
  const decoder = new StringDecoder('utf8');
  let pending = '', remainingIndent = continued ? 0 : indent;
  function* accept(fragment: string, complete: boolean): Generator<string> {
    const skipped = Math.min(fragment.length, remainingIndent);
    remainingIndent -= skipped;
    const text = pending + fragment.slice(skipped);
    for (const { start, end, prefix } of linePieces(text, width, continued)) {
      if (end === text.length && !complete) {
        pending = text.slice(start);
        return;
      }
      yield prefix + text.slice(start, end);
      continued = true;
    }
    pending = '';
    remainingIndent = indent;
    continued = false;
  }
  for await (const bytes of input) {
    const fragments = decoder.write(bytes).split('\n');
    for (const [index, fragment] of fragments.entries()) yield* accept(fragment, index + 1 < fragments.length);
  }
  const tail = decoder.end();
  if (pending || tail) yield* accept(tail, true);
}

class EvidenceReader {
  private readonly cached = new Map<number, Promise<Buffer>>();
  private readonly store: Pick<ResourceRegistry, 'directory' | 'maxBytes'>;
  constructor(
    readonly registry: ResourceRegistry, readonly state: ResourceState, readonly bytes: EvidenceBytes, readonly signal?: AbortSignal,
  ) {
    if (!Number.isSafeInteger(bytes.size) || !Number.isSafeInteger(bytes.compactSize)
        || bytes.compactSize < 1 || bytes.compactSize >= bytes.size
        || !Array.isArray(bytes.chunks) || bytes.chunks.length !== Math.ceil(bytes.size / CHUNK_BYTES)) {
      fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an invalid byte index.');
    }
    this.store = { directory: registry.directory.bind(registry), maxBytes: PACK_BYTES };
  }

  private async chunk(index: number): Promise<Buffer> {
    aborted(this.signal);
    const hit = this.cached.get(index);
    if (hit) return hit;
    const range = this.bytes.chunks[index];
    if (!range || !/^[0-9a-f]{64}\.ebjson$/.test(range.file) || !/^[0-9a-f]{64}$/.test(range.sha256)
        || !Number.isSafeInteger(range.offset) || range.offset < 0 || !Number.isSafeInteger(range.bytes)
        || range.bytes < 1 || range.bytes > PACK_BYTES - range.offset) {
      fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an invalid byte range.');
    }
    if (range.bytes > this.registry.maxBytes) fail('TOO_LARGE', 'Resource artifact exceeds its budget.');
    const read = readPackedRange(this.store, this.state, range, PACK_SUFFIX, this.signal).catch(error => {
      if (error.code === 'DOCUMENT_WORKER_PROTOCOL') fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an invalid byte range.');
      throw error;
    }).then(compressed => {
      let bytes: Buffer;
      try { bytes = inflateRawSync(compressed, { maxOutputLength: CHUNK_BYTES }); }
      catch { fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence could not be decoded.'); }
      const size = Math.min(CHUNK_BYTES, this.bytes.size - index * CHUNK_BYTES);
      if (bytes.length !== size) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an unexpected length.');
      return bytes;
    });
    this.cached.set(index, read);
    if (this.cached.size > FILE_TASKS * 2) this.cached.delete(this.cached.keys().next().value!);
    return read;
  }

  private checkRange(start: number, end: number): void {
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end > this.bytes.size) {
      fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an invalid byte range.');
    }
  }

  async *range(start: number, end: number, fileTasks = FILE_TASKS): AsyncGenerator<Buffer> {
    this.checkRange(start, end);
    if (start === end) return;
    const last = Math.ceil(end / CHUNK_BYTES);
    for (let index = Math.floor(start / CHUNK_BYTES); index < last; index += fileTasks) {
      const batch = [];
      for (let part = index; part < Math.min(index + fileTasks, last); part++) batch.push(this.chunk(part));
      const loaded = await Promise.all(batch);
      aborted(this.signal);
      for (const [part, bytes] of loaded.entries()) {
        const origin = (index + part) * CHUNK_BYTES;
        yield bytes.subarray(Math.max(0, start - origin), Math.min(bytes.length, end - origin));
      }
    }
  }

  async lines(index: EvidenceLines, indent: number, window?: EvidenceWindow): Promise<string[]> {
    const width = this.state.recipe.lineWidth;
    if (!Number.isSafeInteger(index.total) || index.total < 1 || !Number.isSafeInteger(index.end)
        || index.end <= 0 || index.end > this.bytes.size
        || !Number.isSafeInteger(index.textBytes) || index.textBytes < index.total
        || !Array.isArray(index.checkpoints) || index.checkpoints.length !== Math.ceil(index.total / CHECKPOINT_LINES)
        || !Number.isSafeInteger(width) || width < 1) {
      fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an invalid line index.');
    }
    const offset = window?.offset ?? 1;
    if (offset > index.total + 1) fail('OFFSET_OUT_OF_RANGE', `Line offset ${offset} exceeds the ${index.total}-line selected view.`);
    const begin = offset - 1, end = Math.min(index.total, begin + (window?.limit ?? index.total));
    if (begin === end) return [];
    const result: string[] = [];
    const maxBytes = window?.maxBytes;
    let outputBytes = 0;
    for (let first = Math.floor(begin / CHECKPOINT_LINES) * CHECKPOINT_LINES; first < end; first += LINE_BATCH) {
      const checkpoint = index.checkpoints[first / CHECKPOINT_LINES]!;
      const next = Math.ceil(Math.min(first + LINE_BATCH, end) / CHECKPOINT_LINES);
      const startByte = position(checkpoint), endByte = next === index.checkpoints.length ? index.end : position(index.checkpoints[next]);
      const indexedLines = Math.min(index.total, next * CHECKPOINT_LINES) - first;
      if (endByte <= startByte || endByte > index.end || endByte - startByte > indexedLines * (width * 3 + indent + 1)) {
        fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an invalid line range.');
      }
      const input = this.range(startByte, endByte, maxBytes === undefined ? FILE_TASKS : 1);
      const last = Math.min(end, first + LINE_BATCH);
      let number = first;
      for await (const text of formattedRows(input, width, indent, checkpoint < 0)) {
        if (number++ < begin) continue;
        if (maxBytes !== undefined) {
          outputBytes += numberedLineBytes({ number, text });
          if (result.length && outputBytes > maxBytes) return result;
        }
        result.push(text);
        if (maxBytes !== undefined && outputBytes + String(number + 1).length + 3 > maxBytes) return result;
        if (number === last) break;
      }
    }
    if (result.length !== end - begin) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an unexpected line count.');
    return result;
  }

  async compact([start, end]: EvidenceRange, maxBytes = this.bytes.compactSize): Promise<Buffer> {
    this.checkRange(start, end);
    const exact = start === 0 && end === this.bytes.size ? this.bytes.compactSize : undefined;
    checkedExportBytes(exact ?? 0, maxBytes);
    const output = Buffer.allocUnsafe(exact ?? Math.min(end - start, maxBytes));
    let size = 0;
    let quoted = false, escaped = false;
    for await (const bytes of this.range(start, end)) {
      for (const byte of bytes) {
        if (!quoted && byte <= 32) continue;
        output[size++] = byte;
        if (escaped) escaped = false;
        else if (quoted && byte === 92) escaped = true;
        else if (byte === 34) quoted = !quoted;
      }
      checkedExportBytes(size, maxBytes);
    }
    if (quoted || escaped) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an incomplete JSON value.');
    if (exact !== undefined && size !== exact) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook evidence has an unexpected compact length.');
    return output.subarray(0, size);
  }
}

export function readEvidence(
  registry: ResourceRegistry, state: ResourceState, bytes: EvidenceBytes, signal?: AbortSignal,
): EvidenceReader {
  return new EvidenceReader(registry, state, bytes, signal);
}
