import { PuaIssueSamples } from '../font/font-pua-diagnostics.js';
import { resourceReport } from '../resource-report.js';
import { safeLines } from '../resource-projection-utils.js';
import { eachBounded, FILE_TASKS } from '../bounded-tasks.js';
import {
  evidenceLines, readEvidence, storeEvidence, EVIDENCE_BATCH_CHARS,
  type EvidenceBytes, type EvidenceLines, type EvidenceRange, type EvidenceWindow, type EvidenceWriter,
} from './ebook-evidence-store.js';
import type { EbookDocument, EbookSection } from './ebook-parser.js';
import { blockSourceMapEntries, compactSourceMapRows } from '../resource-index.js';
import type { DocumentConfig } from '../service-types.js';
import { checkedExportBytes } from '../export-options.js';
import { prettyJson } from '../resource-payloads.js';
import { fail } from '../resource-projection-utils.js';
import type { ResourceRegistry } from '../resource-registry.js';
import type { PublishedResource, ResourceState, TextResource } from '../resource-types.js';

const SECTION_INDENT = 4;

interface JsonEvidence {
  kind: 'json';
  bytes: EvidenceBytes;
  lines: EvidenceLines;
}

interface SectionEvidence {
  kind: 'section';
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
  | { kind: 'section-meta'; lines: EvidenceLines; report: ReturnType<typeof resourceReport> }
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
  capture?: (range: EvidenceRange) => void, alternate?: EvidenceLines, skipPrefix = false,
): Generator<Buffer> {
  const start = writer.offset + (skipPrefix ? Buffer.byteLength(prefix) : 0);
  const alternateIndent = indent.length;
  let batch = prefix;
  const pieces = prettyJson(value, indent.length / 2);
  for (;;) {
    const piece = pieces.next();
    batch += piece.done ? (comma ? ',\n' : '\n') : piece.value;
    let from = 0;
    while (batch.length - from >= EVIDENCE_BATCH_CHARS || (piece.done && from < batch.length)) {
      const limit = Math.min(batch.length, from + EVIDENCE_BATCH_CHARS);
      let newline = batch.lastIndexOf('\n', limit - 1);
      if (newline < from) {
        // A single long JSON string stays on the scalar-safe streaming path.
        newline = batch.indexOf('\n', limit);
        if (newline < 0) break;
        const trailing = piece.done && comma && newline === batch.length - 1;
        yield* writer.line(batch.slice(from, newline), alternate ? { lines: alternate,
          text: batch.slice(from + alternateIndent, newline - Number(trailing)), indent: alternateIndent } : undefined);
      } else {
        yield* writer.rows(batch.slice(from, newline + 1), alternate ? { lines: alternate, indent: alternateIndent,
          lastComma: Boolean(piece.done && comma && newline === batch.length - 1) } : undefined);
      }
      from = newline + 1;
    }
    if (piece.done) break;
    if (from) batch = batch.slice(from);
  }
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
    kind: 'section', section: index.range(book.sections[0]!), metadata: index.range(book.metadata),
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

function* unresolvedCharacters(book: EbookDocument, samples: PuaIssueSamples) {
  for (const section of book.sections) {
    for (const { node, changes } of section.characterRecovery ?? []) {
      for (const { offset, reading, candidates, omittedCandidates } of changes) {
        if (!candidates?.length) continue;
        samples.add('section ' + section.order + ', node ' + node, reading, candidates, omittedCandidates);
        yield { section: section.order, node, offset, marker: reading, candidates, omittedCandidates };
      }
    }
  }
}

export async function freezeEbookEvidence(
  registry: ResourceRegistry, state: ResourceState, root: TextResource, resources: [string, PublishedResource][],
  { maxArtifactBytes: maxBytes, maxUncompressedBytes }: DocumentConfig, signal?: AbortSignal,
): Promise<string[]> {
  const book = root.raw as EbookDocument, index = new BookIndex();
  const data = await storeEvidence(registry, state, maxBytes, writer => bookLines(writer, book, index), signal, FILE_TASKS, maxUncompressedBytes);
  root.ebookEvidence = { kind: 'book' };
  delete root.raw;
  const sectionViews = new Map(resources);
  const figureMetas: TextResource[] = [];
  await eachBounded(resources, FILE_TASKS, async ([route, resource]) => {
    if (resource.type !== 'text' || resource.raw === undefined || resource.representation === 'embedded-media-original') return;
    if (/^sections\/\d+\/reading\.txt$/.test(route)) {
      resource.ebookEvidence = sectionEvidence(index, resource.raw as EbookDocument);
    } else if (/^meta\/sections\/\d+\/report\.json$/.test(route)) {
      const lines = index.sections.get(resource.raw as EbookSection);
      if (!lines) fail('INVALID_OUTPUT', 'Ebook section metadata is missing a root record.');
      const section = resource.raw as EbookSection;
      const reading = sectionViews.get(`sections/${section.order}/reading.txt`);
      const report = resourceReport(state, reading?.type === 'text' ? reading : resource, {
        coverage: { section: section.order, href: section.href, supplemental: !!section.supplemental },
      });
      resource.ebookEvidence = { kind: 'section-meta', lines, report };
    } else if (/^meta\/figures\/\d+\/record\.json$/.test(route)) {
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
        yield* record(writer, resource.raw, '', '', false, undefined, lines);
      }
    }, signal);
    for (let i = 0; i < figureMetas.length; i++) {
      const resource = figureMetas[i]!;
      resource.ebookEvidence = { kind: 'figure-meta', bytes: storedFigures.bytes, lines: figureLines[i]! };
      resource.lines = [];
      delete resource.raw;
    }
  }
  const samples = new PuaIssueSamples();
  const storedMap = await storeEvidence(registry, state, maxBytes, function* (writer) {
    const rows = compactSourceMapRows({ totalLines: root.lines.length }, blockSourceMapEntries(root.blocks),
      { unresolvedCharacters: unresolvedCharacters(book, samples) });
    for (const row of rows) yield* writer.line(row);
  }, signal);
  resources.push(
    ['meta/ir.json', view({ kind: 'json', ...data }, root.selection, 'extracted-ir')],
    ['meta/source-map.json', view({ kind: 'json', ...storedMap }, 'reading source map snapshot', 'source-map')],
  );
  return samples.lines();
}

function dataEvidence(state: ResourceState): JsonEvidence {
  const resource = state.resources['meta/ir.json'];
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
  if (evidence.kind === 'section-meta') {
    const prefix = Buffer.from(JSON.stringify(evidence.report).slice(0, -1) + ',"diagnostics":');
    checkedExportBytes(prefix.length + 1, budget);
    const section = await reader.compact([evidence.lines.checkpoints[0]!, evidence.lines.end], budget - prefix.length - 1);
    return Buffer.concat([prefix, section, Buffer.from('}')]);
  }
  if (evidence.kind === 'figure-meta') {
    return reader.compact([evidence.lines.checkpoints[0]!, evidence.lines.end], budget);
  }
  const parts: Buffer[] = [];
  let size = 0;
  const append = (part: Buffer) => { size = checkedExportBytes(size + part.length, budget); parts.push(part); };
  const copy = async (range: EvidenceRange) => append(await reader.compact(range, budget - size));
  append(Buffer.from('{"metadata":'));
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
  if (evidence.kind === 'section-meta') {
    // Splice the book's section slice into its report without duplicating source HTML or decoding unrelated chapters.
    const header = JSON.stringify(evidence.report, null, 2).slice(0, -2) + ',\n  "diagnostics":';
    const before = safeLines(header.split('\n'), state.recipe.lineWidth).lines;
    const total = before.length + evidence.lines.total + 1;
    const start = window?.offset ?? 1;
    if (start > total + 1) fail('OFFSET_OUT_OF_RANGE', `Offset is beyond the ${total}-line selected view.`);
    const end = Math.min(total, start - 1 + (window?.limit ?? total));
    const lines = before.slice(start - 1, end);
    const offset = Math.max(1, start - before.length);
    const limit = Math.min(evidence.lines.total, end - before.length) - offset + 1;
    if (limit > 0) {
      const reader = readEvidence(registry, state, dataEvidence(state).bytes, signal);
      const body = await reader.lines(evidence.lines, SECTION_INDENT, { ...window, offset, limit });
      for (const line of body) lines.push(line);
    }
    if (end === total && start + lines.length === total) lines.push('}');
    return { ...output, lines, ...(window && { lineWindow: { start, total } }) };
  }
  if (evidence.kind === 'json' || evidence.kind === 'figure-meta') {
    const lines = await readEvidence(registry, state, evidence.bytes, signal).lines(evidence.lines, 0, window);
    output = { ...output, lines, ...(window ? { lineWindow: { start: window.offset, total: evidence.lines.total } } : {}) };
  }
  return output;
}
