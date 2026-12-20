import { boundedTasks, FILE_TASKS } from './bounded-tasks.js';
import { aborted, DocumentError } from './errors.js';
import { numberedLineBytes } from './reading-facts.js';
import { readPackedRange, type PackedRange } from './artifact-packs.js';
import type { ResourceRegistry } from './resource-registry.js';
import type { ResourceState } from './resource-types.js';

type LineChunk = { file: string; count: number; range?: undefined } | { range: PackedRange; count: number; file?: undefined };
export interface StoredLines { skip: number; total: number; chunks: LineChunk[] }

export class LineChunkEncoder {
  private batch: string[] = [];
  private size = 2;
  private readonly target: number;
  constructor(maxBytes: number) { this.target = Math.min(128 * 1024, maxBytes); }
  append(line: string) {
    const encoded = JSON.stringify(line), bytes = Buffer.byteLength(encoded);
    const full = this.batch.length && this.size + 1 + bytes > this.target ? this.flush() : undefined;
    this.size += bytes + Number(this.batch.length > 0);
    this.batch.push(encoded);
    return full;
  }
  flush() {
    if (!this.batch.length) return undefined;
    const block = { bytes: Buffer.from('[' + this.batch.join(',') + ']'), count: this.batch.length };
    this.batch = []; this.size = 2;
    return block;
  }
}

export async function storeLines(registry: ResourceRegistry, state: ResourceState, lines: readonly string[], signal?: AbortSignal): Promise<StoredLines> {
  const chunks: LineChunk[] = [], encoder = new LineChunkEncoder(registry.maxBytes);
  await boundedTasks(FILE_TASKS, async start => {
    const save = (block: { bytes: Buffer; count: number }) => {
      const entry = { file: '', count: block.count };
      chunks.push(entry);
      return start(async () => {
        aborted(signal);
        entry.file = await registry.putBytes(state, block.bytes, 'lines');
      });
    };
    for (const line of lines) {
      const block = encoder.append(line);
      if (block) await save(block);
    }
    const last = encoder.flush();
    if (last) await save(last);
  });
  return { skip: 0, total: lines.length, chunks };
}

export function sliceStoredLines(index: StoredLines, offset: number, count: number): StoredLines {
  let skip = index.skip + offset - 1;
  const total = Math.max(0, Math.min(count, index.total - offset + 1));
  let left = total, head = 0;
  const chunks: LineChunk[] = [];
  for (const chunk of index.chunks) {
    if (left <= 0) break;
    if (skip >= chunk.count) { skip -= chunk.count; continue; }
    if (!chunks.length) head = skip;
    chunks.push(chunk);
    left -= chunk.count - skip;
    skip = 0;
  }
  if (left > 0) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored reading does not cover its stated line range.');
  return { skip: head, total, chunks };
}

// Context can contain a distant header and the first line of a wrapped
// cell. Read each contiguous run directly, bounded by the context budget.
export async function loadContextLines(registry: ResourceRegistry, state: ResourceState, index: StoredLines,
  numbers: number[], signal?: AbortSignal) {
  const lines: { number: number; text: string }[] = [];
  let budget = 1024;
  for (let i = 0; i < numbers.length && budget > 0;) {
    const from = numbers[i++]!;
    let count = 1;
    while (i < numbers.length && numbers[i] === from + count) { count++; i++; }
    const loaded = await loadLines(registry, state, index, from, count, signal, budget);
    for (const [j, text] of loaded.entries()) {
      const line = { number: from + j, text };
      budget -= numberedLineBytes(line);
      if (lines.length && budget < 0) return lines;
      lines.push(line);
    }
    if (loaded.length < count) break;
  }
  return lines.sort((a, b) => a.number - b.number);
}

export async function loadLines(registry: ResourceRegistry, state: ResourceState, index: StoredLines,
  offset = 1, limit = index.total, signal?: AbortSignal, maxBytes = Infinity): Promise<string[]> {
  const selection = sliceStoredLines(index, offset, limit);
  const lines: string[] = [];
  let skip = selection.skip;
  let used = 0;
  for (const { file, count, range } of selection.chunks) {
    aborted(signal);
    let bytes: Buffer;
    if (range) {
      bytes = await readPackedRange(registry, state, range, 'wordlines', signal);
    } else {
      if (!/^[a-f0-9]{64}\.lines$/.test(file)) throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid stored reading chunk.');
      bytes = await registry.bytes(state, file);
    }
    const chunk: unknown = JSON.parse(bytes.toString('utf8'));
    if (!Array.isArray(chunk) || chunk.length !== count || !chunk.every(line => typeof line === 'string')) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored reading chunk does not match its line index.');
    }
    for (let i = skip; i < count && lines.length < selection.total; i++) {
      const text: string = chunk[i]!;
      if (maxBytes !== Infinity) {
        used += numberedLineBytes({ number: offset + lines.length, text });
        if (lines.length && used > maxBytes) return lines;
      }
      lines.push(text);
      if (used >= maxBytes) return lines;
    }
    skip = 0;
  }
  aborted(signal);
  return lines;
}
