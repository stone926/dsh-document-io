import { deflateRawSync, inflateRawSync } from 'node:zlib';
import { readPackedRange } from './artifact-packs.js';
import type { PackedRange } from './artifact-packs.js';
import { aborted } from './errors.js';
import { escapeLine } from './line-escape.js';
import { numberedLineBytes } from './reading-facts.js';
import { fail } from './resource-projection-utils.js';
import type { ResourceRegistry } from './resource-registry.js';
import type { ResourceState } from './resource-types.js';

const RECORD_BYTES = 16 * 1024;
const BLOCK_BYTES = 512 * 1024;
const SUFFIX = 'wordjson';

export interface JsonLineWindow { offset: number; limit: number; maxBytes: number }
type Chunk = [endLine: number, bytes: number, range: PackedRange];
export interface VirtualJsonLines { total: number; chunks: Chunk[] }

type Record = [depth: number, before: string, after: string, count: number, value?: unknown];
interface Measure { bytes: number; count: number }
type JsonObject = { [key: string]: unknown };

export class JsonArray {
  constructor(readonly items: Iterable<unknown>, readonly compact = false) {}
}

function measure(value: unknown, result: Measure): boolean {
  if (value instanceof JsonArray) return false;
  if (value === null || typeof value !== 'object') {
    result.bytes += typeof value === 'string' ? value.length * 6 + 2 : 30;
    result.count++;
    return result.bytes <= RECORD_BYTES;
  }
  result.bytes += 2;
  result.count++;
  if (Array.isArray(value)) {
    if (!value.length) return true;
    result.count++;
    for (const member of value) {
      result.bytes++;
      if (!measure(member, result)) return false;
    }
  } else {
    let populated = false;
    for (const key of Object.keys(value)) {
      const member = (value as JsonObject)[key];
      if (member === undefined) continue;
      populated = true;
      result.bytes += key.length * 6 + 4;
      if (!measure(member, result)) return false;
    }
    if (populated) result.count++;
  }
  return result.bytes <= RECORD_BYTES;
}

function* members(value: object): Generator<{ before: string; value: unknown }> {
  if (Array.isArray(value) || value instanceof JsonArray) {
    for (const member of value instanceof JsonArray ? value.items : value) yield { before: '', value: member ?? null };
    return;
  }
  for (const key of Object.keys(value)) {
    const member = (value as JsonObject)[key];
    if (member !== undefined) yield { before: `${JSON.stringify(key)}: `, value: member };
  }
}

function* records(value: unknown, depth = 0, before = '', after = '', compactItem = false): Generator<{ record: Record; bytes: number }> {
  if (compactItem && !(value instanceof JsonArray)) {
    const serialized = JSON.stringify(value ?? null);
    const bytes = before.length * 3 + serialized.length * 2 + after.length + 40;
    yield { record: [depth, before + serialized, after, 1], bytes };
    return;
  }
  const bytes = before.length * 3 + after.length + 40;
  const size = { bytes, count: 0 };
  if (measure(value, size) || value === null || typeof value !== 'object') {
    yield { record: [depth, before, after, size.count, value ?? null], bytes: size.bytes };
    return;
  }
  const list = Array.isArray(value) || value instanceof JsonArray;
  const compactChildren = value instanceof JsonArray && value.compact;
  const open = list ? '[' : '{', close = list ? ']' : '}';
  let pending: { before: string; value: unknown } | undefined;
  for (const item of members(value)) {
    if (pending) yield* records(pending.value, depth + 1, pending.before, ',', compactChildren);
    else yield { record: [depth, before + open, '', 1], bytes };
    pending = item;
  }
  if (pending) {
    yield* records(pending.value, depth + 1, pending.before, '', compactChildren);
    yield { record: [depth, close, after, 1], bytes: 40 };
  } else yield { record: [depth, before + open + close, after, 1], bytes };
}

export function storeVirtualJsonLines(value: unknown, maxBytes: number,
  append: (bytes: Buffer) => PackedRange, signal?: AbortSignal): VirtualJsonLines {
  const chunks: Chunk[] = [];
  const target = Math.min(BLOCK_BYTES, Math.floor(maxBytes / 2));
  let total = 0, batch: Record[] = [], size = 0;
  const save = () => {
    aborted(signal);
    const bytes = Buffer.from(JSON.stringify(batch));
    chunks.push([total, bytes.length, append(deflateRawSync(bytes, { level: 1 }))]);
    batch = [];
    size = 0;
  };
  for (const { record, bytes } of records(value)) {
    if (batch.length && size + bytes > target) save();
    size += bytes;
    total += record[3];
    batch.push(record);
  }
  if (batch.length) save();
  return { total, chunks };
}

function invalid(): never {
  fail('RESOURCE_REPRODUCTION_MISMATCH', 'The stored JSON range does not match its line index.');
}

function firstChunk(chunks: readonly Chunk[], offset: number): number {
  let lo = 0, hi = chunks.length;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    if (chunks[mid]![0] < offset) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

function displayLines([depth, before, after, count, value]: Record): string[] {
  const indent = '  '.repeat(depth);
  const lines = value === undefined ? [''] : JSON.stringify(value, null, 2).split('\n');
  if (lines.length !== count) invalid();
  lines[0] = before + lines[0];
  lines[count - 1] += after;
  return lines.map(line => escapeLine(indent + line, { keepTab: true, embedded: true }));
}

async function readChunk(registry: ResourceRegistry, state: ResourceState, chunk: Chunk, count: number, signal?: AbortSignal): Promise<Record[]> {
  const [, bytes, range] = chunk;
  if (!Number.isSafeInteger(bytes) || bytes < 1) invalid();
  const compressed = await readPackedRange(registry, state, range, SUFFIX, signal);
  let rows: Record[];
  try {
    const exact = inflateRawSync(compressed, { maxOutputLength: bytes });
    if (exact.length !== bytes) invalid();
    rows = JSON.parse(exact.toString());
  } catch { return invalid(); }
  if (!Array.isArray(rows)) invalid();
  let covered = 0;
  for (const row of rows) {
    if (!Array.isArray(row) || !Number.isSafeInteger(row[0]) || row[0] < 0 || row[0] > 1024
        || typeof row[1] !== 'string' || typeof row[2] !== 'string' || !Number.isSafeInteger(row[3]) || row[3] < 1) invalid();
    covered += row[3];
  }
  if (covered !== count) invalid();
  return rows;
}

export async function loadVirtualJsonLines(registry: ResourceRegistry, state: ResourceState, index: VirtualJsonLines,
  { offset, limit, maxBytes }: JsonLineWindow, signal?: AbortSignal): Promise<string[]> {
  const { total, chunks } = index;
  if (!Number.isSafeInteger(total) || total < 1 || !Array.isArray(chunks) || chunks.at(-1)?.[0] !== total) invalid();
  if (offset > total + 1) fail('OFFSET_OUT_OF_RANGE', `Line offset ${offset} exceeds the ${total}-line selected view.`);
  const end = Math.min(total, offset + limit - 1);
  const lines: string[] = [];
  let bytes = 0;
  for (let index = firstChunk(chunks, offset); index < chunks.length; index++) {
    aborted(signal);
    const chunk = chunks[index]!;
    let first = (chunks[index - 1]?.[0] ?? 0) + 1;
    for (const record of await readChunk(registry, state, chunk, chunk[0] - first + 1, signal)) {
      const last = first + record[3] - 1;
      if (last >= offset) {
        const formatted = displayLines(record);
        for (let number = Math.max(first, offset); number <= Math.min(end, last); number++) {
          const text = formatted[number - first]!;
          bytes += numberedLineBytes({ number, text });
          if (lines.length && bytes > maxBytes) return lines;
          lines.push(text);
          if (number === end || bytes + numberedLineBytes({ number: number + 1, text: '' }) > maxBytes) return lines;
        }
      }
      first = last + 1;
    }
  }
  if (lines.length !== Math.max(0, end - offset + 1)) invalid();
  return lines;
}
