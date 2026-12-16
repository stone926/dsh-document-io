import { readPackedRange, storeBufferPacks, type PackedRange } from '../artifact-packs.js';
import { eachBounded, FILE_TASKS } from '../bounded-tasks.js';
import { aborted, DocumentError } from '../errors.js';
import { numberedLineBytes } from '../reading-facts.js';
import { jsonLines, ResourcePayloads } from '../resource-payloads.js';
import { hash, type ResourceRegistry } from '../resource-registry.js';
import type { ResourceState, TextResource } from '../resource-types.js';
import { decodeStoredText, encodeStoredText } from '../stored-text.js';
import { buildCompactSourceMap } from '../resource-index.js';

const CHUNK_BYTES = 64 * 1024;
const PACK_BYTES = 4 * 1024 * 1024;
const PACK_SUFFIX = 'pptevidence';

export type PresentationEvidence = ({ artifact: string } | { chunks: PackedRange[] }) & { text?: true; preformatted?: true };

function compactEvidence(raw: unknown, maxBytes: number): Buffer | undefined {
  try {
    const text = JSON.stringify(raw);
    if (text !== undefined && Buffer.byteLength(text) <= maxBytes) return Buffer.from(text);
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
  }
  return undefined;
}

async function storeEvidence(registry: ResourceRegistry, state: ResourceState, raw: unknown, signal?: AbortSignal): Promise<PresentationEvidence> {
  const compact = compactEvidence(raw, registry.maxBytes);
  if (!compact) {
    const payloads = new ResourcePayloads(await registry.directory(state.mount), registry.maxBytes, signal);
    return { artifact: await payloads.save(raw) };
  }
  if (compact.length <= CHUNK_BYTES) return { artifact: await registry.putBytes(state, compact, 'json') };

  const encoded: [number, Buffer][] = [];
  for (let offset = 0; offset < compact.length; offset += CHUNK_BYTES) {
    aborted(signal);
    encoded.push([offset, await encodeStoredText(compact.subarray(offset, offset + CHUNK_BYTES))]);
  }
  const locations = await storeBufferPacks(registry, state, encoded, PACK_SUFFIX, PACK_BYTES, signal);
  return { chunks: encoded.map(([offset, bytes]) => ({ ...locations.get(offset)!, sha256: hash(bytes) })) };
}

async function storeTextBytes(registry: ResourceRegistry, state: ResourceState, bytes: Buffer, signal?: AbortSignal): Promise<PresentationEvidence> {
  if (bytes.length <= CHUNK_BYTES) return { artifact: await registry.putBytes(state, bytes, 'json'), text: true, preformatted: true };
  const encoded: [number, Buffer][] = [];
  for (let offset = 0; offset < bytes.length; offset += CHUNK_BYTES) {
    aborted(signal);
    encoded.push([offset, await encodeStoredText(bytes.subarray(offset, offset + CHUNK_BYTES))]);
  }
  const locations = await storeBufferPacks(registry, state, encoded, PACK_SUFFIX, PACK_BYTES, signal);
  return { chunks: encoded.map(([offset, chunk]) => ({ ...locations.get(offset)!, sha256: hash(chunk) })), text: true, preformatted: true };
}

export async function publishPresentationEvidence(registry: ResourceRegistry, state: ResourceState, view: TextResource,
  serializerVersion: string, slide: number | undefined, signal?: AbortSignal): Promise<void> {
  const base = slide === undefined ? 'meta/' : `meta/slides/${slide}/`;
  const publish = async (route: string, raw: unknown, selection: string | undefined, representation: string) => {
    aborted(signal);
    const evidence = await storeEvidence(registry, state, raw, signal);
    aborted(signal);
    registry.publish(state, base + route, { type: 'text', lines: [], presentationEvidence: { ...evidence, text: true },
      selection, representation, references: [], alerts: [], processedUnits: 1, totalUnits: 1 });
    return evidence;
  };
  const compactMap = buildCompactSourceMap(serializerVersion, view.lines.length, view.blocks);
  const data = await publish('ir.json', view.raw, view.selection, slide === undefined ? 'extracted-ir-v4' : 'source-slide-records-v4');
  const mapBytes = Buffer.from(compactMap.lines.join('\n') + '\n');
  const mapEvidence = await storeTextBytes(registry, state, mapBytes, signal);
  registry.publish(state, base + 'source-map.json', {
    type: 'text',
    lines: [],
    presentationEvidence: mapEvidence,
    selection: slide === undefined ? 'reading source map snapshot' : view.selection,
    representation: 'source-map-v5',
    references: [],
    alerts: [],
    processedUnits: 1,
    totalUnits: 1,
  });
  delete view.raw;
  view.presentationEvidence = data;
}

async function readChunks(registry: ResourceRegistry, state: ResourceState, chunks: PackedRange[], signal?: AbortSignal): Promise<Buffer> {
  const directory = await registry.directory(state.mount);
  const packs = { directory: async () => directory, maxBytes: PACK_BYTES };
  const limit = Math.min(CHUNK_BYTES, registry.maxBytes);
  const decoded: Buffer[] = [];
  await eachBounded(chunks.entries(), FILE_TASKS, async ([index, chunk]) => {
    if (chunk.bytes > limit) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Resource artifact exceeds its budget.');
    const stored = await readPackedRange(packs, state, chunk, PACK_SUFFIX, signal);
    decoded[index] = await decodeStoredText(stored, limit);
  });
  aborted(signal);
  return Buffer.concat(decoded);
}

export async function readPresentationEvidence(registry: ResourceRegistry, state: ResourceState,
  resource: TextResource, signal?: AbortSignal): Promise<unknown> {
  const evidence = resource.presentationEvidence;
  if (!evidence) return resource.raw;
  aborted(signal);
  if ('chunks' in evidence) return JSON.parse((await readChunks(registry, state, evidence.chunks, signal)).toString('utf8'));
  const { artifact } = evidence;
  if (artifact.endsWith('.payload')) {
    return new ResourcePayloads(await registry.directory(state.mount), registry.maxBytes, signal).load(artifact);
  }
  const bytes = await registry.bytes(state, artifact);
  aborted(signal);
  return JSON.parse(bytes.toString('utf8'));
}

export async function readPresentationText(registry: ResourceRegistry, state: ResourceState,
  evidence: PresentationEvidence, signal?: AbortSignal): Promise<string> {
  aborted(signal);
  if ('chunks' in evidence) return (await readChunks(registry, state, evidence.chunks, signal)).toString('utf8');
  return (await registry.bytes(state, evidence.artifact)).toString('utf8');
}

export async function materializePresentationEvidence(registry: ResourceRegistry, state: ResourceState,
  resource: TextResource, includeRaw: boolean, window?: { offset: number; limit: number; maxBytes?: number }, signal?: AbortSignal): Promise<TextResource> {
  const evidence = resource.presentationEvidence;
  if (!evidence || (!includeRaw && !evidence.text)) return resource;
  if (evidence.preformatted) {
    const text = await readPresentationText(registry, state, evidence, signal);
    const allLines = text.endsWith('\n') ? text.slice(0, -1).split('\n') : text.split('\n');
    const output = { ...resource, ...(includeRaw ? { raw: JSON.parse(text) } : {}) };
    if (!window) return { ...output, lines: allLines };
    const { offset, limit, maxBytes = Infinity } = window;
    const lines: string[] = [];
    let bytes = 0;
    for (let i = offset; i <= allLines.length && lines.length < limit; i++) {
      const line = allLines[i - 1]!;
      bytes += numberedLineBytes({ number: i, text: line });
      if (lines.length && bytes > maxBytes) break;
      lines.push(line);
    }
    return { ...output, lines, lineWindow: { start: offset, total: allLines.length } };
  }
  const raw = await readPresentationEvidence(registry, state, resource, signal);
  const output = { ...resource, ...(includeRaw && { raw }) };
  if (!evidence.text) return output;
  return materializeJsonText(output, raw, window, signal);
}

export function materializeJsonText(resource: TextResource, raw: unknown,
  window?: { offset: number; limit: number; maxBytes?: number }, signal?: AbortSignal): TextResource {
  if (!window) return { ...resource, lines: Array.from(jsonLines(raw)) };
  const { offset, limit, maxBytes = Infinity } = window;
  const lines: string[] = [];
  let total = 0, bytes = 0, end = offset + limit - 1;
  for (const line of jsonLines(raw)) {
    if ((++total & 1023) === 0) aborted(signal);
    if (total < offset || total > end) continue;
    bytes += numberedLineBytes({ number: total, text: line });
    if (lines.length && bytes > maxBytes) end = total;
    else lines.push(line);
  }
  return { ...resource, lines, lineWindow: { start: offset, total } };
}
