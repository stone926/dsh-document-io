import { createHash } from 'node:crypto';
import { addressedName, storeAddressed } from './addressed-files.js';
import { boundedTasks, FILE_TASKS } from './bounded-tasks.js';
import { readArtifact } from './cache.js';
import { aborted, DocumentError } from './errors.js';
import { decodeStoredText, encodeStoredText } from './stored-text.js';

const NATIVE_JSON_CHARACTERS = 16 * 1024;

function remainingCharacters(value: unknown, budget: number): number {
  if (typeof value === 'string') return budget - value.length - 2;
  if (value === null || typeof value === 'number' || typeof value === 'boolean' || value === undefined) return budget - 8;
  if (typeof value !== 'object') return -1;
  budget -= 8;
  if (Array.isArray(value)) {
    for (let index = 0; index < value.length && budget >= 0; index++) budget = remainingCharacters(value[index], budget);
    return budget;
  }
  const prototype: unknown = Object.getPrototypeOf(value);
  if (prototype !== Object.prototype && prototype !== null) return -1;
  for (const key of Object.keys(value)) {
    budget = remainingCharacters((value as Record<string, unknown>)[key], budget - key.length - 4);
    if (budget < 0) break;
  }
  return budget;
}

function nativeJson(value: unknown, depth: number): string {
  const text = JSON.stringify(value, null, 2);
  return depth ? text.replaceAll('\n', '\n' + '  '.repeat(depth)) : text;
}

export function* prettyJson(value: unknown, depth = 0, recordArrays = false): Generator<string> {
  if (value === null || typeof value !== 'object') { yield JSON.stringify(value) ?? 'null'; return; }
  if (remainingCharacters(value, NATIVE_JSON_CHARACTERS) >= 0) { yield nativeJson(value, depth); return; }
  const inner = '\n' + '  '.repeat(depth + 1);
  let entries = 0;
  if (Array.isArray(value)) {
    yield '[';
    if (recordArrays && value.length >= 256) {
      for (const item of value) {
        yield (entries++ ? ',' : '') + inner;
        if (remainingCharacters(item, NATIVE_JSON_CHARACTERS) >= 0) yield JSON.stringify(item) ?? 'null';
        else yield* prettyJson(item, depth + 1, recordArrays);
      }
      yield '\n' + '  '.repeat(depth) + ']';
      return;
    }
    let start = 0, budget = NATIVE_JSON_CHARACTERS;
    for (let index = 0; index <= value.length; index++) {
      const rest = index < value.length ? remainingCharacters(value[index], budget) : -1;
      if (rest >= 0) { budget = rest; continue; }
      if (index > start) {
        const run = JSON.stringify(value.slice(start, index), null, 2).slice(1, -2);
        yield (entries ? ',' : '') + (depth ? run.replaceAll('\n', '\n' + '  '.repeat(depth)) : run);
        entries += index - start;
      }
      if (index === value.length) break;
      start = index; budget = remainingCharacters(value[index], NATIVE_JSON_CHARACTERS);
      if (budget >= 0) continue;
      yield (entries ? ',' : '') + inner;
      yield* prettyJson(value[index], depth + 1, recordArrays);
      entries++; start = index + 1; budget = NATIVE_JSON_CHARACTERS;
    }
    if (entries) yield '\n' + '  '.repeat(depth);
    yield ']';
    return;
  }
  yield '{';
  for (const key of Object.keys(value)) {
    const item = (value as Record<string, unknown>)[key];
    if (item === undefined) continue;
    yield (entries++ ? ',' : '') + inner + JSON.stringify(key) + ': ';
    yield* prettyJson(item, depth + 1, recordArrays);
  }
  if (entries) yield '\n' + '  '.repeat(depth);
  yield '}';
}

export function resourceDigest(value: unknown) {
  const digest = createHash('sha256');
  for (const chunk of prettyJson(value)) digest.update(chunk);
  return digest.update('\n').digest('hex');
}

export function* jsonLines(value: unknown, recordArrays = false): Generator<string> {
  if (value === undefined) { yield 'undefined'; return; }
  let pending = '';
  for (const chunk of prettyJson(value, 0, recordArrays)) {
    const lines = chunk.split('\n');
    pending += lines[0]!;
    for (let index = 1; index < lines.length; index++) { yield pending; pending = lines[index]!; }
  }
  yield pending;
}

function derivedLines(value: Record<string, unknown>) {
  if (value.raw === undefined || !Array.isArray(value.lines)) return false;
  let index = 0;
  for (const line of jsonLines(value.raw)) if (line !== value.lines[index++]) return false;
  return index === value.lines.length;
}

const digest = (bytes: Buffer) => createHash('sha256').update(bytes).digest('hex');
const NODE_NAME = /^[a-f0-9]{64}\.payload$/;
const invalid = () => new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Invalid resource payload tree.', { stage: 'register' });
const mismatch = () => new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored resource payload failed its content digest check.');
type Kind = 'a' | 'o' | 's';
type Encoding = Generator<string, string, string>;
export interface PayloadLocator { payload: string; key?: string | number }
const referencedPayload = (reference: string) => (JSON.parse(reference) as ['r', string])[1];

export class ResourcePayloads {
  readonly chunkBytes: number;
  constructor(readonly directory: string, readonly maxBytes: number, readonly signal?: AbortSignal, readonly indexed?: Map<object, PayloadLocator | undefined>) {
    this.chunkBytes = Math.min(64 * 1024, maxBytes);
  }

  private *group(kind: Kind, entries: Iterable<string>): Encoding {
    const parts: string[] = [];
    let batch: string[] = [], size = 16;
    const wrap = (items: string[]) => `["${kind}",[${items.join(',')}]]`;
    for (const entry of entries) {
      const bytes = Buffer.byteLength(entry) + 1;
      if (batch.length && size + bytes > this.chunkBytes) {
        parts.push(yield wrap(batch)); batch = []; size = 16;
      }
      batch.push(entry); size += bytes;
    }
    if (!parts.length) return wrap(batch);
    if (batch.length) parts.push(yield wrap(batch));
    while (Buffer.byteLength(parts.join(',')) + 24 > this.chunkBytes && parts.length > 1) {
      const next: string[] = [];
      let batch: string[] = [], size = 24;
      for (const part of parts) {
        if (batch.length && size + part.length + 1 > this.chunkBytes) {
          next.push(yield `["c","${kind}",[${batch.join(',')}]]`); batch = []; size = 24;
        }
        batch.push(part); size += part.length + 1;
      }
      if (batch.length) next.push(yield `["c","${kind}",[${batch.join(',')}]]`);
      if (next.length >= parts.length) throw invalid();
      parts.splice(0, parts.length, ...next);
    }
    return `["c","${kind}",[${parts.join(',')}]]`;
  }

  private *encode(
    value: unknown,
    memo: WeakMap<object, string>,
    ancestors = new Set<object>(),
    indexedFound?: { value: boolean },
  ): Encoding {
    aborted(this.signal);
    if (value !== null && typeof value === 'object') {
      const cached = memo.get(value);
      if (cached !== undefined && !this.indexed?.has(value)) return cached;
    }
    let encoded: string;
    let subtreeIndexed = false;
    if (typeof value === 'string' && value.length > this.chunkBytes / 12) {
      const width = Math.max(1, Math.floor(this.chunkBytes / 12));
      function* fragments() {
        for (let offset = 0; offset < (value as string).length; offset += width) yield JSON.stringify((value as string).slice(offset, offset + width));
      }
      encoded = yield* this.group('s', fragments());
    } else if (value !== null && typeof value === 'object') {
      if (ancestors.has(value)) throw invalid();
      ancestors.add(value);
      if (this.indexed?.has(value)) subtreeIndexed = true;
      const array = Array.isArray(value), object = value as Record<string, unknown>;
      const derive = !array && derivedLines(object);
      const parts: string[] = [];
      let batch: string[] = [], size = 16;
      let selected: [object, string | number][] = [];
      const kind = array ? 'a' : 'o';
      const wrap = (items: string[]) => `["${kind}",[${items.join(',')}]]`;
      const indexed = this.indexed;
      function* flush(items: string[], leaves: [object, string | number][]): Encoding {
        const reference = yield wrap(items), payload = referencedPayload(reference);
        for (const [leaf, key] of leaves) indexed!.set(leaf, { payload, key });
        return reference;
      }
      const childFlag = { value: false };
      const entries: Iterable<[string | number, unknown]> = array ? value.entries() : Object.entries(object);
      for (const [key, item] of entries) {
        if (!array && item === undefined) continue;
        childFlag.value = false;
        let child = derive && key === 'lines' ? `["d",${yield* this.encode(object.raw, memo, ancestors, childFlag)}]` : yield* this.encode(item, memo, ancestors, childFlag);
        if (childFlag.value) subtreeIndexed = true;
        if (Buffer.byteLength(child) > this.chunkBytes / 2) child = yield child;
        const entry = array ? child : `[${JSON.stringify(key)},${child}]`;
        const bytes = Buffer.byteLength(entry) + 1;
        if (batch.length && size + bytes > this.chunkBytes) { parts.push(yield* flush(batch, selected)); batch = []; selected = []; size = 16; }
        if (item !== null && typeof item === 'object' && indexed?.has(item)) {
          if (child.startsWith('["r",')) indexed.set(item, { payload: referencedPayload(child) });
          else selected.push([item, array ? batch.length : key]);
        }
        batch.push(entry); size += bytes;
      }
      if (!parts.length) encoded = selected.length ? yield* flush(batch, selected) : wrap(batch);
      else {
        if (batch.length) parts.push(yield* flush(batch, selected));
        encoded = `["m","${kind}",${yield* this.group('a', parts)}]`;
      }
      ancestors.delete(value);
    } else encoded = JSON.stringify(value) ?? 'null';
    if (Buffer.byteLength(encoded) > this.chunkBytes / 2) {
      const reference = yield encoded;
      if (value !== null && typeof value === 'object' && this.indexed?.has(value)) this.indexed.set(value, { payload: referencedPayload(reference) });
      if (value !== null && typeof value === 'object' && !subtreeIndexed) memo.set(value, reference);
      if (subtreeIndexed && indexedFound) indexedFound.value = true;
      return reference;
    }
    if (encoded.startsWith('["r",') && value !== null && typeof value === 'object' && this.indexed?.has(value)) this.indexed.set(value, { payload: referencedPayload(encoded) });
    if (value !== null && typeof value === 'object' && !subtreeIndexed) memo.set(value, encoded);
    if (subtreeIndexed && indexedFound) indexedFound.value = true;
    return encoded;
  }

  async save(value: unknown): Promise<string> {
    const name = await boundedTasks(FILE_TASKS, async start => {
      const scheduled = new Set<string>();
      const persist = async (text: string) => {
        aborted(this.signal);
        const bytes = Buffer.from(text);
        if (bytes.length > this.maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Resource payload node exceeds its budget.', { stage: 'register', reason: 'payload-budget-exceeded' });
        const node = addressedName(bytes, 'payload');
        if (!scheduled.has(node)) {
          scheduled.add(node);
          await start(async () => storeAddressed(this.directory, node, await encodeStoredText(bytes)));
        }
        return node;
      };
      const iterator = this.encode(value, new WeakMap<object, string>());
      let step = iterator.next();
      while (!step.done) step = iterator.next(`["r",${JSON.stringify(await persist(step.value))}]`);
      return persist(step.value);
    });
    if (value !== null && typeof value === 'object' && this.indexed?.has(value) && !this.indexed.get(value)) this.indexed.set(value, { payload: name });
    return name;
  }

  private async node(name: string): Promise<unknown> {
    aborted(this.signal);
    if (!NODE_NAME.test(name)) throw invalid();
    const bytes = await decodeStoredText(await readArtifact(this.directory, name, this.maxBytes), this.maxBytes);
    if (digest(bytes) !== name.slice(0, 64)) throw mismatch();
    try { return JSON.parse(bytes.toString('utf8')); } catch { throw invalid(); }
  }

  async load(name: string, selectedKey?: string | number): Promise<unknown> {
    const completed = new Map<string, unknown>();
    const active = new Set<string>();
    const reading = new Map<string, Promise<unknown>>();
    const read = (node: string): Promise<unknown> => {
      let pending = reading.get(node);
      if (!pending) {
        pending = this.node(node);
        pending.catch(() => {});
        reading.set(node, pending);
      }
      return pending;
    };
    const value = async (node: string, key?: string | number): Promise<unknown> => {
      if (completed.has(node)) {
        reading.delete(node);
        return structuredClone(completed.get(node));
      }
      if (active.has(node)) throw invalid();
      active.add(node);
      try {
        const encoded = await read(node);
        reading.delete(node);
        const selection = key === undefined ? encoded : selectedEntry(encoded, key);
        const names = referencedNodes(selection);
        const decodedNodes: unknown[] = [];
        for (let index = 0; index < names.length; index++) {
          const ahead = Math.min(names.length, index + FILE_TASKS);
          for (let next = index + 1; next < ahead; next++) if (!completed.has(names[next]!)) void read(names[next]!);
          decodedNodes.push(await value(names[index]!));
        }
        let next = 0;
        const decoded = decodeNode(selection, reference => {
          if (names[next] !== reference) throw invalid();
          return decodedNodes[next++];
        });
        completed.set(node, decoded);
        return decoded;
      } finally { active.delete(node); }
    };
    try {
      return await value(name, selectedKey);
    } finally {
      await Promise.allSettled(reading.values());
    }
  }
}

function combine(kind: unknown, values: unknown[]): unknown {
  if (kind === 's') { if (!values.every(value => typeof value === 'string')) throw invalid(); return values.join(''); }
  if (kind === 'a') { if (!values.every(Array.isArray)) throw invalid(); return values.flat(); }
  if (kind === 'o') {
    const result: Record<string, unknown> = {};
    for (const value of values) {
      if (!value || typeof value !== 'object' || Array.isArray(value)) throw invalid();
      for (const [key, item] of Object.entries(value)) Object.defineProperty(result, key, { value: item, enumerable: true, writable: true, configurable: true });
    }
    return result;
  }
  throw invalid();
}

function decodeNode(node: unknown, referenced: (name: string) => unknown): unknown {
  if (node === null || typeof node === 'string' || typeof node === 'number' || typeof node === 'boolean') return node;
  if (!Array.isArray(node)) throw invalid();
  const [tag, body, tail] = node;
  if (tag === 'v') { if (body !== null && typeof body === 'object') throw invalid(); return body; }
  if (tag === 'r') { if (typeof body !== 'string') throw invalid(); return referenced(body); }
  if (tag === 'd') return Array.from(jsonLines(decodeNode(body, referenced)));
  if (tag === 'm') { const parts = decodeNode(tail, referenced); if (!Array.isArray(parts)) throw invalid(); return combine(body, parts); }
  if (tag === 'c') { if (!Array.isArray(tail)) throw invalid(); return combine(body, tail.map(part => decodeNode(part, referenced))); }
  if (!Array.isArray(body)) throw invalid();
  if (tag === 'a' || tag === 's') {
    const values = body.map(item => decodeNode(item, referenced));
    return tag === 's' ? combine('s', values) : values;
  }
  if (tag === 'o') {
    const value: Record<string, unknown> = {};
    for (const entry of body) {
      if (!Array.isArray(entry) || typeof entry[0] !== 'string') throw invalid();
      Object.defineProperty(value, entry[0], { value: decodeNode(entry[1], referenced), enumerable: true, writable: true, configurable: true });
    }
    return value;
  }
  throw invalid();
}

function selectedEntry(node: unknown, key: string | number): unknown {
  if (!Array.isArray(node) || !Array.isArray(node[1])) throw invalid();
  const [tag, entries] = node;
  if (tag === 'a' && typeof key === 'number' && Number.isSafeInteger(key) && key >= 0 && key < entries.length) return entries[key];
  if (tag === 'o' && typeof key === 'string') {
    let chosen: unknown;
    for (const entry of entries) {
      if (!Array.isArray(entry) || typeof entry[0] !== 'string') throw invalid();
      if (entry[0] === key) chosen = entry[1];
    }
    if (chosen !== undefined) return chosen;
  }
  throw invalid();
}

function referencedNodes(node: unknown, names: string[] = []): string[] {
  if (!Array.isArray(node)) return names;
  const [tag, body, tail] = node;
  if (tag === 'r') { if (typeof body === 'string') names.push(body); }
  else if (tag === 'd') referencedNodes(body, names);
  else if (tag === 'm') referencedNodes(tail, names);
  else if (tag === 'c') { if (Array.isArray(tail)) for (const part of tail) referencedNodes(part, names); }
  else if (tag === 'a' || tag === 's') { if (Array.isArray(body)) for (const item of body) referencedNodes(item, names); }
  else if (tag === 'o') { if (Array.isArray(body)) for (const entry of body) if (Array.isArray(entry)) referencedNodes(entry[1], names); }
  return names;
}
