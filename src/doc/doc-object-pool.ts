import { createHash } from 'node:crypto';
import type { CfbEntry, CfbFile, CfbStream } from '../cfb/cfb-file.js';
import { cfbDirectoryNameKey } from '../cfb/cfb-tree.js';
import { DOC_ARTIFACT_LIMIT, type DocBinaryConfig, type OriginalDocSource } from './doc-binary-source.js';
import type { DocFieldEquation } from './doc-fields-types.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { parseAxmathContents } from '../word/word-axmath.js';
import { EquationError } from '../word/word-equation-stream.js';
import { compObjProgId } from '../word/word-embedded-object.js';
import { decodeEquationNative } from '../word/word-mtef.js';

export interface StreamInventory { path: string; bytes: number }

const equationNativeKey = cfbDirectoryNameKey('Equation Native');
const contentsKey = cfbDirectoryNameKey('Contents');

export interface DocStorageEvidence {
  sourceId: string;
  route: string;
  locator: { kind: 'doc-binary'; storage: string };
  streams: StreamInventory[];
  activity: 'unknown';
  normalizedLinks: string[];
  mapping: 'unknown';
  interpretation: string;
  embeddedMath: DocFieldEquation[];
  embeddedSources: Record<string, unknown>[];
}

function compareNames(left: string, right: string): number {
  for (let index = 0; index < Math.min(left.length, right.length);) {
    const a = left.codePointAt(index)!, b = right.codePointAt(index)!;
    if (a !== b) return a - b;
    index += a > 0xffff ? 2 : 1;
  }
  return left.length - right.length;
}

function* paths(file: CfbFile): Generator<{ path: CfbEntry[]; entry: CfbEntry }> {
  const children = new Map<number, CfbEntry[]>();
  for (const entry of file.entries) {
    if (entry.parentId === null) continue;
    let siblings = children.get(entry.parentId);
    if (!siblings) children.set(entry.parentId, siblings = []);
    siblings.push(entry);
  }
  for (const siblings of children.values()) {
    siblings.sort((a, b) => compareNames(a.name, b.name));
  }
  const stack = [{ entries: children.get(0) ?? [], index: 0 }], path: CfbEntry[] = [];
  while (stack.length) {
    const level = stack.at(-1)!;
    const entry = level.entries[level.index++];
    if (!entry) {
      stack.pop();
      path.pop();
      continue;
    }
    path.push(entry);
    yield { path, entry };
    const nested = children.get(entry.id);
    if (nested?.length) stack.push({ entries: nested, index: 0 });
    else path.pop();
  }
}

function equationSource(stream: CfbStream, path: string, storage: string, streamName: string,
  originalSha256: string, inlineRemaining: number) {
  const hash = createHash('sha256');
  let data: Buffer | undefined;
  if (stream.size <= 1_000_028) {
    data = stream.read(0, stream.size);
    hash.update(data);
  } else {
    for (let offset = 0; offset < stream.size; offset += 65536) hash.update(stream.read(offset, Math.min(65536, stream.size - offset)));
  }
  const sha256 = hash.digest('hex');
  const evidence = { path, storage, stream: streamName, origin: 'original-binary', originalSha256, bytes: stream.size,
    sha256, mediaType: 'application/octet-stream' };
  const embedded = data !== undefined && stream.size <= inlineRemaining;
  return { data, sha256, inlineBytes: embedded ? stream.size : 0, evidence: { ...evidence,
    ...(embedded ? { encoding: 'base64', data: data!.toString('base64') } : {
      encoding: 'original-source',
      reason: 'Exact stream bytes remain in the identified original DOC; inline source evidence exceeds its per-stream or total budget.',
    }),
  } };
}

function readStorageEquation(data: Buffer | undefined, sha256: string, path: string, axmath: boolean,
  provenance: Record<string, unknown>): DocFieldEquation {
  const scope = 'original-storage-evidence';
  try {
    if (!data) throw new EquationError(axmath ? 'AXMATH_BUDGET_EXCEEDED' : 'MTEF_BUDGET_EXCEEDED',
      'Equation source stream exceeds the 1 MB interpretation budget.');
    const result = axmath ? parseAxmathContents(data) : decodeEquationNative(data);
    if (axmath) {
      Object.assign(result.provenance, { stream: 'Contents', streamOffset: 0, streamBytes: data.length, streamSha256: sha256 });
      for (const diagnostic of result.diagnostics) diagnostic.streamOffset = diagnostic.offset;
    }
    Object.assign(result.provenance, provenance);
    return { ...result, path, scope, status: result.diagnostics.length ? 'partial' : 'ready' };
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    if (!(error instanceof EquationError)) throw error;
    return { path, scope, status: 'unavailable', code: error.code, message: error.message.slice(0, 500), offset: error.offset,
      streamOffset: error.streamOffset ?? error.offset, errorType: axmath ? 'AxMathError' : 'MtefError', provenance };
  }
}

export function inventoryDocObjects(source: OriginalDocSource, config: DocBinaryConfig) {
  const { file, sha256 } = source;
  const pool = file.entry('ObjectPool');
  const objects: DocStorageEvidence[] = [], streams: StreamInventory[] = [];
  const byStorage = new Map<number, DocStorageEvidence>();
  const maximum = config.maxArtifactBytes ?? DOC_ARTIFACT_LIMIT;
  let inlineRemaining = Math.min(32 * 1024 ** 2, Math.floor(maximum / 4)), pathBytes = 0;
  for (const { path, entry } of paths(file)) {
    const inPool = pool !== undefined && path[0] === pool;
    if (entry.type === 'storage' && inPool && path.length === 2) {
      const ordinal = objects.length + 1;
      const record: DocStorageEvidence = { sourceId: `binary-storage-${ordinal}`, route: `binary/storages/${ordinal}`,
        locator: { kind: 'doc-binary', storage: `${pool.name}/${entry.name}` }, streams: [], activity: 'unknown',
        normalizedLinks: [], mapping: 'unknown',
        interpretation: 'Original binary storage evidence; live usage and body occurrence mapping are unverified.',
        embeddedMath: [], embeddedSources: [] };
      byStorage.set(entry.id, record);
      objects.push(record);
    }
    if (entry.type !== 'stream') continue;
    const name = path.map(part => part.name).join('/');
    pathBytes += Buffer.byteLength(name);
    if (pathBytes > maximum) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Original DOC inventory exceeds its artifact budget.');
    const item = { path: name, bytes: entry.size };
    streams.push(item);
    const storage = inPool && path[1] && byStorage.get(path[1].id);
    if (!storage) continue;
    storage.streams.push(item);
    const streamKey = cfbDirectoryNameKey(entry.name);
    const native = streamKey === equationNativeKey;
    if (!native) {
      if (streamKey !== contentsKey) continue;
      const metadata = file.stream([...path.slice(0, -1).map(part => part.name), '\x01CompObj']);
      if (!metadata || metadata.size > 4096 || compObjProgId(metadata.read(0, metadata.size))?.toLowerCase() !== 'equation.axmath') continue;
    }
    const provenance = { path: name, storage: storage.locator.storage, stream: entry.name, originalSha256: sha256,
      sourceKind: 'original-doc-stream', activation: 'none', liveUsage: 'unverified', mapping: 'unknown' };
    const evidence = equationSource(file.stream(entry)!, name, storage.locator.storage, entry.name, sha256, inlineRemaining);
    inlineRemaining -= evidence.inlineBytes;
    storage.embeddedSources.push(evidence.evidence);
    storage.embeddedMath.push(readStorageEquation(evidence.data, evidence.sha256, name, !native, provenance));
  }
  const protectionIndicators = streams.filter(item => /drm|encryptioninfo|encryptedpackage|dataspaces|irm/i.test(item.path)).map(item => item.path);
  return { objects, streams, protectionIndicators };
}
