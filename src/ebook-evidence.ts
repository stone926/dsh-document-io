import { eachBounded, FILE_TASKS } from './bounded-tasks.js';
import {
  evidenceLines, readEvidence, storeEvidence, EVIDENCE_BATCH_CHARS,
  type EvidenceBytes, type EvidenceLines, type EvidenceRange, type EvidenceWindow, type EvidenceWriter,
} from './ebook-evidence-store.js';
import type { EbookDocument, EbookSection } from './ebook-parser.js';
import { buildCompactSourceMap } from './resource-index.js';
import type { LineBlock } from './grid-types.js';
import { checkedExportBytes } from './export-options.js';
import { jsonLines } from './resource-payloads.js';
import { fail } from './resource-projection-utils.js';
import type { ResourceRegistry } from './resource-registry.js';
import type { PublishedResource, ResourceState, TextResource } from './resource-types.js';

const SECTION_INDENT = 4;
export const EBOOK_SOURCE_MAP_SERIALIZER_VERSION = 'ebook-reading-v13';

interface JsonEvidence {
  kind: 'json';
  bytes: EvidenceBytes;
  lines: EvidenceLines;
}

interface SectionEvidence {
  kind: 'section';
  schema: EbookDocument['schema'];
  section: EvidenceRange;
  metadata: EvidenceRange;
  texts: EvidenceRange[];
  pictures: EvidenceRange[];
  tables: EvidenceRange[];
  linkTargets?: EvidenceRange[];
}

export type EbookEvidence =
  | JsonEvidence
  | { kind: 'book' }
  | { kind: 'section-meta'; lines: EvidenceLines }
  | { kind: 'figure-meta'; bytes: EvidenceBytes; lines: EvidenceLines }
  | SectionEvidence;

class BookIndex {
  readonly values = new WeakMap<object, EvidenceRange>();
  readonly targets = new Map<string, EvidenceRange>();
  readonly sections = new WeakMap<EbookSection, EvidenceLines>();

  range(value: object): EvidenceRange {
    const range = this.values.get(value);
    if (!range) fail('INVALID_OUTPUT', 'Ebook section evidence is missing a root record.');
    return range;
  }
}

function* record(
  writer: EvidenceWriter, value: unknown, prefix: string, indent: string, comma: boolean,
  capture?: (range: EvidenceRange) => void, alternate?: EvidenceLines, skipPrefix = false, alternateIndent = SECTION_INDENT,
): Generator<Buffer> {
  const start = writer.offset + (skipPrefix ? Buffer.byteLength(prefix) : 0);
  let left = prefix;
  let batch = '';
  function* flush(lastComma: boolean): Generator<Buffer> {
    if (!batch) return;
    yield* writer.rows(batch, alternate ? { lines: alternate, indent: alternateIndent, lastComma } : undefined);
    batch = '';
  }
  const lines = jsonLines(value);
  for (let item = lines.next(); !item.done;) {
    const following = lines.next();
    const suffix = following.done && comma ? ',' : '';
    const text = left + item.value + suffix;
    if (batch.length && batch.length + text.length >= EVIDENCE_BATCH_CHARS) yield* flush(false);
    if (text.length >= EVIDENCE_BATCH_CHARS) {
      yield* writer.line(text, alternate ? { lines: alternate, text: item.value, indent: alternateIndent } : undefined);
    } else batch += text + '\n';
    left = indent;
    item = following;
  }
  yield* flush(comma);
  const end = writer.offset - (comma ? 2 : 1);
  capture?.([start, end]);
  if (alternate) alternate.end = end;
}

function* bookLines(writer: EvidenceWriter, book: EbookDocument, index: BookIndex): Generator<Buffer> {
  const fields = Object.entries(book).filter(([, value]) => value !== undefined);
  yield* writer.line('{');
  for (const [number, [field, value]] of fields.entries()) {
    const comma = number + 1 < fields.length;
    const key = `  ${JSON.stringify(field)}: `;
    if ((field === 'sections' || field === 'texts' || field === 'pictures' || field === 'tables') && (value as object[]).length) {
      yield* writer.line(key + '[');
      const values = value as object[];
      for (const [position, item] of values.entries()) {
        let alternate: EvidenceLines | undefined;
        if (field === 'sections') {
          alternate = evidenceLines();
          index.sections.set(item as EbookSection, alternate);
        }
        yield* record(writer, item, '    ', '    ', position + 1 < values.length, range => index.values.set(item, range), alternate);
      }
      yield* writer.line(`  ]${comma ? ',' : ''}`);
      continue;
    }
    if (field === 'linkTargets') {
      const targets = Object.entries(value as NonNullable<EbookDocument['linkTargets']>);
      if (targets.length) {
        yield* writer.line(key + '{');
        for (const [position, [name, target]] of targets.entries()) {
          yield* record(writer, target, `    ${JSON.stringify(name)}: `, '    ', position + 1 < targets.length,
            range => index.targets.set(name, range));
        }
        yield* writer.line(`  }${comma ? ',' : ''}`);
        continue;
      }
    }
    yield* record(writer, value, key, '  ', comma, range => {
      if (field === 'metadata') index.values.set(book.metadata, range);
    }, undefined, true);
  }
  yield* writer.line('}');
}

function joinedRanges(ranges: Iterable<EvidenceRange>): EvidenceRange[] {
  const result: EvidenceRange[] = [];
  for (const range of ranges) {
    const previous = result.at(-1);
    if (previous && previous[1] + 2 === range[0]) previous[1] = range[1];
    else result.push([...range]);
  }
  return result;
}

function sectionEvidence(index: BookIndex, book: EbookDocument): SectionEvidence {
  return {
    kind: 'section', schema: book.schema, section: index.range(book.sections[0]!), metadata: index.range(book.metadata),
    texts: joinedRanges(book.texts.map(item => index.range(item))),
    pictures: joinedRanges(book.pictures.map(item => index.range(item))),
    tables: joinedRanges(book.tables.map(item => index.range(item))),
    ...(book.linkTargets ? { linkTargets: joinedRanges(Object.keys(book.linkTargets).map(name => {
      const range = index.targets.get(name);
      if (!range) fail('INVALID_OUTPUT', 'Ebook section evidence is missing a root link target.');
      return range;
    })) } : {}),
  };
}

function view(evidence: JsonEvidence, selection: string | undefined, representation: string): TextResource {
  return { type: 'text', lines: [], ebookEvidence: evidence, selection, representation, references: [], alerts: [], processedUnits: 1, totalUnits: 1 };
}

async function jsonEvidence(
  registry: ResourceRegistry, state: ResourceState, value: unknown, maxBytes: number, signal?: AbortSignal, fileTasks?: number,
): Promise<JsonEvidence> {
  const stored = await storeEvidence(registry, state, maxBytes, writer => record(writer, value, '', '', false), signal, fileTasks);
  return { kind: 'json', ...stored };
}

export async function freezeEbookEvidence(
  registry: ResourceRegistry, state: ResourceState, root: TextResource, resources: [string, PublishedResource][],
  sourceMap: unknown, maxBytes: number, signal?: AbortSignal,
): Promise<void> {
  const book = root.raw as EbookDocument, index = new BookIndex();
  const data = await storeEvidence(registry, state, maxBytes, writer => bookLines(writer, book, index), signal);
  root.ebookEvidence = { kind: 'book' };
  delete root.raw;
  const figureMetas: TextResource[] = [];
  await eachBounded(resources, FILE_TASKS, async ([route, resource]) => {
    if (resource.type !== 'text' || resource.raw === undefined) return;
    if (/^sections\/\d+\/reading\.txt$/.test(route)) {
      resource.ebookEvidence = sectionEvidence(index, resource.raw as EbookDocument);
    } else if (/^sections\/\d+\/meta\.json$/.test(route)) {
      const lines = index.sections.get(resource.raw as EbookSection);
      if (!lines) fail('INVALID_OUTPUT', 'Ebook section metadata is missing a root record.');
      resource.ebookEvidence = { kind: 'section-meta', lines };
    } else if (/^body\/figures\/\d+\/meta\.json$/.test(route)) {
      figureMetas.push(resource);
      return;
    } else if (route.endsWith('.json')) {
      resource.ebookEvidence = await jsonEvidence(registry, state, resource.raw, maxBytes, signal, 1);
      resource.lines = [];
    } else {
      resource.rawArtifact = await registry.putBytes(state, Buffer.from(JSON.stringify(resource.raw)), 'json');
    }
    delete resource.raw;
  });
  if (figureMetas.length) {
    const figureLines: EvidenceLines[] = [];
    const storedFigures = await storeEvidence(registry, state, maxBytes, function* (writer) {
      for (const resource of figureMetas) {
        const lines = evidenceLines();
        figureLines.push(lines);
        yield* record(writer, resource.raw, '', '', false, undefined, lines, false, 0);
      }
    }, signal);
    for (let i = 0; i < figureMetas.length; i++) {
      const resource = figureMetas[i]!;
      resource.ebookEvidence = { kind: 'figure-meta', bytes: storedFigures.bytes, lines: figureLines[i]! };
      resource.lines = [];
      delete resource.raw;
    }
  }
  const mapInput = sourceMap as { serializerVersion?: string; totalLines?: number; blocks?: LineBlock[] };
  const compact = buildCompactSourceMap(
    mapInput.serializerVersion ?? EBOOK_SOURCE_MAP_SERIALIZER_VERSION,
    mapInput.totalLines ?? root.lines.length,
    mapInput.blocks ?? root.blocks,
  );
  const storedMap = await storeEvidence(registry, state, maxBytes, function* (writer) {
    for (const line of compact.lines) yield* writer.line(line);
  }, signal);
  resources.push(
    ['data.json', view({ kind: 'json', ...data }, root.selection, 'extracted-ir-v4')],
    ['source-map.json', view({ kind: 'json', ...storedMap }, 'reading source map snapshot', 'source-map-v5')],
  );
}

function dataEvidence(state: ResourceState): JsonEvidence {
  const resource = state.resources['data.json'];
  const evidence = resource?.type !== 'image' ? resource?.ebookEvidence : undefined;
  if (evidence?.kind !== 'json') fail('RESOURCE_REPRODUCTION_MISMATCH', 'Stored ebook root evidence is missing.');
  return evidence;
}

export async function exportEbookEvidence(
  registry: ResourceRegistry, state: ResourceState, evidence: EbookEvidence, signal?: AbortSignal, maxBytes?: number,
): Promise<Buffer> {
  const commonBytes = evidence.kind === 'json' || evidence.kind === 'figure-meta' ? evidence.bytes : dataEvidence(state).bytes;
  const budget = Math.min(maxBytes ?? registry.maxBytes, registry.maxBytes);
  const reader = readEvidence(registry, state, commonBytes, signal);
  if (evidence.kind === 'json' || evidence.kind === 'book') return reader.compact([0, commonBytes.size], budget);
  if (evidence.kind === 'section-meta' || evidence.kind === 'figure-meta') {
    return reader.compact([evidence.lines.checkpoints[0]!, evidence.lines.end], budget);
  }
  const parts: Buffer[] = [];
  let size = 0;
  const append = (part: Buffer) => { size = checkedExportBytes(size + part.length, budget); parts.push(part); };
  const copy = async (range: EvidenceRange) => append(await reader.compact(range, budget - size));
  append(Buffer.from(`{"schema":${JSON.stringify(evidence.schema)},"metadata":`));
  await copy(evidence.metadata);
  append(Buffer.from(',"sections":['));
  await copy(evidence.section);
  append(Buffer.from(']'));
  for (const field of ['texts', 'pictures', 'tables', 'linkTargets'] as const) {
    const ranges = evidence[field];
    if (!ranges) continue;
    const object = field === 'linkTargets';
    append(Buffer.from(`,${JSON.stringify(field)}:${object ? '{' : '['}`));
    for (const [position, range] of ranges.entries()) {
      if (position) append(Buffer.from(','));
      await copy(range);
    }
    append(Buffer.from(object ? '}' : ']'));
  }
  append(Buffer.from('}'));
  return Buffer.concat(parts, size);
}

export async function readEbookRaw(
  registry: ResourceRegistry, state: ResourceState, evidence: EbookEvidence, signal?: AbortSignal,
): Promise<unknown> {
  return JSON.parse((await exportEbookEvidence(registry, state, evidence, signal)).toString('utf8'));
}

export async function materializeEbookEvidence(
  registry: ResourceRegistry, state: ResourceState, resource: TextResource, raw: boolean,
  window?: EvidenceWindow, signal?: AbortSignal,
): Promise<TextResource> {
  const evidence = resource.ebookEvidence;
  if (!evidence) return resource;
  let output = raw ? { ...resource, raw: await readEbookRaw(registry, state, evidence, signal) } : resource;
  if (evidence.kind === 'json' || evidence.kind === 'section-meta' || evidence.kind === 'figure-meta') {
    const bytes = evidence.kind === 'json' || evidence.kind === 'figure-meta' ? evidence.bytes : dataEvidence(state).bytes;
    const indent = evidence.kind === 'section-meta' ? SECTION_INDENT : 0;
    const lines = await readEvidence(registry, state, bytes, signal).lines(evidence.lines, indent, window);
    output = { ...output, lines, ...(window ? { lineWindow: { start: window.offset, total: evidence.lines.total } } : {}) };
  }
  return output;
}
