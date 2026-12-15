import { writeDigestFile } from '../digest-file.js';
import { DocumentError } from '../errors.js';
import { Interner } from '../value-interner.js';
import type { WordGraph, WordMetadataHead } from './word-types.js';

export const WORD_GRAPH_STORE = 'word-graph-rows-v1';
export const WORD_GRAPH_SUFFIX = 'jsonl';

type Row = Record<string, unknown>;
interface Template { base: Row; vary: string[]; shared: string[]; refs: string[] }
interface Definitions { strings?: string[]; values?: unknown[]; attributes?: Template[]; representations?: Template[]; issues?: Template[] }
interface Family {
  shared: ReadonlySet<string>;
  refs: ReadonlySet<string>;
}

const ROW_FAMILIES = ['objects', 'representations', 'issues'] as const;
const OBJECT_KEYS = ['sourceId', 'kind', 'storyId', 'parentId', 'route', 'locator', 'childIds', 'attributes', 'representationIds', 'issueIds'];
const LOCATOR_KEYS = ['kind', 'origin', 'part', 'nodePath'];
const NO_KEYS: ReadonlySet<string> = new Set();
const OWNER_KEYS: ReadonlySet<string> = new Set(['sourceId', 'ownerId']);
const ATTRIBUTES: Family = { shared: new Set(['style']), refs: NO_KEYS };
const REPRESENTATIONS: Family = { shared: new Set(['provenance']), refs: OWNER_KEYS };
const ISSUES: Family = { shared: new Set(['fallback']), refs: OWNER_KEYS };
const ROWS_PER_CHUNK = 4096;
const MAX_TEMPLATES = 65_536;
const MAX_CONSTANT_LENGTH = 64;
const FIRST_TEMPLATE_LIMIT = 16;
const VARYING_VALUES = 4;

function invalid(): never {
  throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word graph store.');
}

function isRecord(value: unknown): value is Row {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function sameKeys(keys: readonly string[], expected: readonly string[]): boolean {
  if (keys.length !== expected.length) return false;
  for (let at = 0; at < keys.length; at++) if (keys[at] !== expected[at]) return false;
  return true;
}

function constantKey(value: unknown): string {
  if (typeof value === 'string') return `"${value.length}:${value}`;
  return value === null ? 'n' : value === true ? 't' : value === false ? 'f' : typeof value === 'number' ? `#${value}` : 'e';
}

interface Shape {
  keys: string[];
  rowKeys: Set<string>;
  templates: Map<string, number>;
  seen: Map<string, Set<string>>;
  limit: number;
}

const CONSTANT = 0, VARY = 1, SHARED = 2, REF = 3;

class TemplateTable {
  pending: Template[] = [];
  private count = 0;
  private readonly shapes = new Map<string, Shape>();
  private recent?: Shape;
  private readonly roles: number[] = [];

  constructor(private readonly family: Family, private readonly encoder: StoreEncoder) {}

  private shape(keys: string[]): Shape | undefined {
    if (this.recent && sameKeys(keys, this.recent.keys)) return this.recent;
    const name = keys.join('\u0001');
    let shape = this.shapes.get(name);
    if (!shape) {
      if (keys.includes('__proto__')) return undefined;
      shape = { keys, rowKeys: new Set(), templates: new Map(), seen: new Map(), limit: FIRST_TEMPLATE_LIMIT };
      this.shapes.set(name, shape);
    }
    return this.recent = shape;
  }

  encode(row: Row, out: unknown[]): boolean {
    const keys = Object.keys(row), shape = this.shape(keys);
    if (!shape) return false;
    let key = this.describe(shape, row);
    if (key === undefined) return false;
    let index = shape.templates.get(key);
    if (index === undefined) {
      while (shape.templates.size >= shape.limit) {
        if (!this.adapt(shape)) continue;
        key = this.describe(shape, row)!;
        break;
      }
      if (this.encoder.templates >= MAX_TEMPLATES) return false;
      index = this.define(shape, row, key);
    }
    out.push(index);
    const { roles } = this, { encoder } = this;
    for (let at = 0; at < keys.length; at++) {
      const role = roles[at]!;
      if (role === VARY) out.push(row[keys[at]!]);
      else if (role === REF) out.push(encoder.reference(row[keys[at]!] as string));
    }
    for (let at = 0; at < keys.length; at++) if (roles[at] === SHARED) out.push(encoder.shared(row[keys[at]!] as object));
    return true;
  }

  private describe(shape: Shape, row: Row): string | undefined {
    const { keys, rowKeys } = shape, { roles, family } = this;
    let key = '';
    for (let at = 0; at < keys.length; at++) {
      const name = keys[at]!, value = row[name];
      let role = VARY;
      if (value === undefined) return undefined;
      if (typeof value === 'string') {
        if (family.refs.has(name)) role = REF;
        else if (value.length <= MAX_CONSTANT_LENGTH && !rowKeys.has(name)) role = CONSTANT;
      } else if (value === null || typeof value === 'boolean' || typeof value === 'number') {
        if (!rowKeys.has(name)) role = CONSTANT;
      } else if (typeof value !== 'object') return undefined;
      else if (Array.isArray(value)) {
        if (!value.length) role = CONSTANT;
      } else if (family.shared.has(name) && this.encoder.shared(value) >= 0) role = SHARED;
      roles[at] = role;
      key += role === CONSTANT ? constantKey(value) : role === VARY ? 'v' : role === SHARED ? 's' : 'r';
      key += '\u0001';
    }
    return key;
  }

  private adapt(shape: Shape): boolean {
    let most: string | undefined, count = 0;
    for (const [name, values] of shape.seen) if (values.size > count) { most = name; count = values.size; }
    if (most === undefined || count < VARYING_VALUES) {
      shape.limit *= 2;
      return false;
    }
    shape.rowKeys.add(most);
    shape.templates.clear();
    shape.seen.clear();
    return true;
  }

  private define(shape: Shape, row: Row, key: string): number {
    const base: Row = {}, vary: string[] = [], shared: string[] = [], refs: string[] = [];
    const { roles } = this;
    for (const [at, name] of shape.keys.entries()) {
      const role = roles[at]!;
      base[name] = role === CONSTANT ? row[name] : null;
      if (role === CONSTANT) {
        let values = shape.seen.get(name);
        if (!values) shape.seen.set(name, values = new Set());
        values.add(constantKey(row[name]));
      } else if (role === SHARED) shared.push(name);
      else {
        vary.push(name);
        if (role === REF) refs.push(name);
      }
    }
    const index = this.count++;
    this.encoder.templates++;
    shape.templates.set(key, index);
    this.pending.push({ base, vary, shared, refs });
    return index;
  }
}

class StoreEncoder {
  templates = 0;
  private readonly positions = new Map<string, number>();
  private readonly strings = new Map<string, number>();
  private pendingStrings: string[] = [];
  private readonly values = new Interner<object>(Infinity, 4096);
  private writtenValues = 0;
  private readonly attributes = new TemplateTable(ATTRIBUTES, this);
  private readonly representations = new TemplateTable(REPRESENTATIONS, this);
  private readonly issues = new TemplateTable(ISSUES, this);

  constructor(objects: readonly unknown[]) {
    for (const [index, object] of objects.entries()) {
      const id = isRecord(object) ? object.sourceId : undefined;
      if (typeof id === 'string' && !this.positions.has(id)) this.positions.set(id, index);
    }
  }

  reference(id: string): number | string {
    return this.positions.get(id) ?? id;
  }

  shared(value: object): number {
    return this.values.index(value);
  }

  private string(value: string): number {
    let index = this.strings.get(value);
    if (index === undefined) {
      index = this.strings.size;
      this.strings.set(value, index);
      this.pendingStrings.push(value);
    }
    return index;
  }

  definitions(): Definitions | undefined {
    const definitions: Definitions = {};
    if (this.pendingStrings.length) {
      definitions.strings = this.pendingStrings;
      this.pendingStrings = [];
    }
    if (this.values.values.length > this.writtenValues) {
      definitions.values = this.values.values.slice(this.writtenValues);
      this.writtenValues = this.values.values.length;
    }
    for (const family of ['attributes', 'representations', 'issues'] as const) {
      const table = this[family];
      if (!table.pending.length) continue;
      definitions[family] = table.pending;
      table.pending = [];
    }
    for (const _ in definitions) return definitions;
    return undefined;
  }

  stories(stories: unknown): unknown {
    if (!Array.isArray(stories)) return stories;
    return stories.map(story => isRecord(story) && Array.isArray(story.rootIds) && story.rootIds.every(id => typeof id === 'string')
      ? { ...story, rootIds: story.rootIds.map(id => this.reference(id as string)) } : story);
  }

  row(family: typeof ROW_FAMILIES[number], row: unknown): unknown {
    if (!isRecord(row)) return invalid();
    if (family === 'objects') return this.object(row);
    const out: unknown[] = [];
    return this[family].encode(row, out) ? out : row;
  }

  private object(object: Row): unknown {
    const { sourceId, kind, storyId, parentId, route, locator, childIds, attributes, representationIds, issueIds } = object;
    if (!sameKeys(Object.keys(object), OBJECT_KEYS) || typeof sourceId !== 'string' || typeof kind !== 'string' || typeof storyId !== 'string'
      || parentId !== null && typeof parentId !== 'string' || typeof route !== 'string' || !isRecord(locator) || !isRecord(attributes)
      || !Array.isArray(childIds) || !Array.isArray(representationIds) || !Array.isArray(issueIds)) return object;
    const children = new Array<number | string>(childIds.length);
    for (let at = 0; at < childIds.length; at++) {
      const id: unknown = childIds[at];
      if (typeof id !== 'string') return object;
      children[at] = this.reference(id);
    }
    const out: unknown[] = [sourceId, this.string(kind), this.string(storyId), parentId === null ? null : this.reference(parentId), route,
      locator.kind === 'ooxml' && typeof locator.origin === 'string' && typeof locator.part === 'string' && Array.isArray(locator.nodePath)
        && sameKeys(Object.keys(locator), LOCATOR_KEYS) ? [this.string(locator.origin), this.string(locator.part), locator.nodePath] : locator,
      children, representationIds, issueIds];
    if (!this.attributes.encode(attributes, out)) out.push(-1, attributes);
    return out;
  }
}

export function* wordGraphStoreLines(graph: WordGraph): Generator<string> {
  const encoder = new StoreEncoder(Array.isArray(graph.objects) ? graph.objects : invalid());
  const keys = Object.keys(graph), head: Row = {};
  for (const key of keys) {
    const value = graph[key];
    if ((ROW_FAMILIES as readonly string[]).includes(key)) {
      if (!Array.isArray(value)) invalid();
    } else head[key] = key === 'stories' ? encoder.stories(value) : value;
  }
  yield JSON.stringify({ schema: WORD_GRAPH_STORE, keys, graph: head });
  for (const family of ROW_FAMILIES) {
    const rows = graph[family] as unknown[] | undefined;
    if (!rows) continue;
    for (let start = 0; start < rows.length; start += ROWS_PER_CHUNK) {
      const end = Math.min(rows.length, start + ROWS_PER_CHUNK), chunk = new Array<unknown>(end - start);
      for (let at = start; at < end; at++) chunk[at - start] = encoder.row(family, rows[at]);
      const definitions = encoder.definitions();
      if (definitions) yield JSON.stringify({ define: definitions });
      yield JSON.stringify({ [family]: chunk });
    }
  }
}

function tooLarge(): never {
  throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word graph exceeds its artifact budget.', { stage: 'parse' });
}

export function encodeWordGraphStore(graph: WordGraph, maxBytes: number): Buffer {
  const chunks: Buffer[] = [];
  let bytes = 0;
  for (const line of wordGraphStoreLines(graph)) {
    const data = Buffer.from(`${line}\n`);
    bytes += data.length;
    if (bytes > maxBytes) tooLarge();
    chunks.push(data);
  }
  return Buffer.concat(chunks, bytes);
}

export function writeWordGraphStore(graph: WordGraph, file: string, maxBytes: number): { bytes: number; sha256: string } {
  return writeDigestFile(file, maxBytes, tooLarge, output => {
    for (const line of wordGraphStoreLines(graph)) output.write(`${line}\n`);
  });
}

function freeze(value: unknown): void {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return;
  Object.freeze(value);
  for (const item of Object.values(value)) freeze(item);
}

function at<T>(table: readonly T[], index: unknown): T {
  if (typeof index !== 'number' || !(index >= 0 && index < table.length)) return invalid();
  return table[index] as T;
}

export async function readWordMetadataHead(verify: (observe: (chunk: Buffer) => void) => Promise<void>): Promise<WordMetadataHead> {
  const chunks: Buffer[] = [];
  let ended = false;
  await verify(chunk => {
    if (ended) return;
    const newline = chunk.indexOf(10);
    ended = newline >= 0;
    chunks.push(Buffer.from(ended ? chunk.subarray(0, newline) : chunk));
  });
  if (!ended) return invalid();
  let head: unknown;
  try { head = JSON.parse(Buffer.concat(chunks).toString('utf8')); } catch { return invalid(); }
  if (!isRecord(head) || head.schema !== WORD_GRAPH_STORE || !isRecord(head.graph)) return invalid();
  const value = head.graph;
  if (value.schemaVersion !== 'word-graph-v1' || !isRecord(value.source) || !Array.isArray(value.stories)
      || !value.stories.every(story => isRecord(story) && Array.isArray(story.rootIds))) return invalid();
  return { schemaVersion: value.schemaVersion, source: value.source, stories: value.stories, normalization: value.normalization };
}

export function decodeWordGraphStore(bytes: Buffer): WordGraph {
  try { return decode(bytes); }
  catch (error) {
    if (error instanceof DocumentError) throw error;
    return invalid();
  }
}

function decode(bytes: Buffer): WordGraph {
  const strings: string[] = [], values: unknown[] = [], ids: string[] = [];
  const templates: Record<'attributes' | 'representations' | 'issues', Template[]> = { attributes: [], representations: [], issues: [] };
  const rows: Record<typeof ROW_FAMILIES[number], Row[]> = { objects: [], representations: [], issues: [] };
  const positional: number[] = [];
  let head: { schema?: unknown; keys?: unknown; graph?: unknown } | undefined;

  const expand = (row: unknown[], start: number, table: Template[]): Row => {
    const template = at(table, row[start]), out: Row = { ...template.base };
    let next = start + 1;
    for (const key of template.vary) out[key] = row[next++];
    for (const key of template.shared) out[key] = at(values, row[next++]);
    if (next !== row.length) invalid();
    return out;
  };
  const owned = (row: unknown, table: Template[]): Row => {
    if (!Array.isArray(row)) return isRecord(row) ? row : invalid();
    const out = expand(row, 0, table);
    for (const key of at(table, row[0]).refs) if (typeof out[key] === 'number') out[key] = at(ids, out[key]);
    return out;
  };
  const object = (row: unknown): Row => {
    if (!Array.isArray(row)) {
      if (!isRecord(row)) return invalid();
      ids.push(String(row.sourceId));
      return row;
    }
    const locator: unknown = row[5];
    const attributes = row[9] === -1 && row.length === 11 && isRecord(row[10]) ? row[10] : expand(row, 9, templates.attributes);
    ids.push(row[0] as string);
    positional.push(rows.objects.length);
    return { sourceId: row[0], kind: at(strings, row[1]), storyId: at(strings, row[2]), parentId: row[3], route: row[4],
      locator: Array.isArray(locator) ? { kind: 'ooxml', origin: at(strings, locator[0]), part: at(strings, locator[1]), nodePath: locator[2] } : locator,
      childIds: row[6], attributes, representationIds: row[7], issueIds: row[8] };
  };

  for (let start = 0; start < bytes.length;) {
    let end = bytes.indexOf(10, start);
    if (end < 0) end = bytes.length;
    const line: unknown = end > start ? JSON.parse(bytes.toString('utf8', start, end)) : undefined;
    start = end + 1;
    if (!isRecord(line)) continue;
    if (!head) {
      if (line.schema !== WORD_GRAPH_STORE || !Array.isArray(line.keys) || !isRecord(line.graph)) invalid();
      head = line;
    } else if (isRecord(line.define)) {
      const define = line.define as Definitions;
      if (define.strings) for (const value of define.strings) strings.push(value);
      if (define.values) for (const value of define.values) { freeze(value); values.push(value); }
      for (const family of ['attributes', 'representations', 'issues'] as const) {
        for (const template of define[family] ?? []) {
          if (!isRecord(template.base) || !Array.isArray(template.vary) || !Array.isArray(template.shared) || !Array.isArray(template.refs)) invalid();
          freeze(template.base);
          templates[family].push(template);
        }
      }
    } else if (Array.isArray(line.objects)) for (const row of line.objects) rows.objects.push(object(row));
    else if (Array.isArray(line.representations)) for (const row of line.representations) rows.representations.push(owned(row, templates.representations));
    else if (Array.isArray(line.issues)) for (const row of line.issues) rows.issues.push(owned(row, templates.issues));
    else invalid();
  }
  if (!head) return invalid();

  const name = (reference: unknown): unknown => typeof reference === 'number' ? at(ids, reference) : reference;
  for (const position of positional) {
    const item = rows.objects[position]!, children = item.childIds as unknown[];
    item.parentId = name(item.parentId);
    for (let index = 0; index < children.length; index++) children[index] = name(children[index]);
  }
  const stored = head.graph as Row, graph: Row = {};
  for (const key of head.keys as unknown[]) {
    if (typeof key !== 'string') return invalid();
    if (key === 'objects' || key === 'representations' || key === 'issues') graph[key] = rows[key];
    else graph[key] = stored[key];
  }
  if (Array.isArray(graph.stories)) {
    for (const story of graph.stories) if (isRecord(story) && Array.isArray(story.rootIds)) story.rootIds = story.rootIds.map(name);
  }
  return graph as WordGraph;
}
