import { createHash } from 'node:crypto';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { ArtifactPackWriter } from '../artifact-packs.js';
import { eachBounded, FILE_TASKS } from '../bounded-tasks.js';
import { aborted, DocumentError } from '../errors.js';
import { storeVirtualJsonLines } from '../virtual-json-lines.js';
import type { VirtualJsonLines } from '../virtual-json-lines.js';
import type { ResourceRegistry } from '../resource-registry.js';
import type { ResourceState, TextResource } from '../resource-types.js';
import { wordReadingOptions } from './word-build-output.js';
import { projectWordEvidence } from './word-projector.js';
import type { WordBuiltFile, WordEvidenceResult, WordReadingRequest } from './word-reader-types.js';
import { addWordSourceAlerts, hasOriginalFieldEquations } from './word-reading-view.js';
import type { WordEvidenceRoute, WordGraph } from './word-types.js';

export const WORD_EVIDENCE_SCHEMA = 'word-evidence-window-v3';

export interface WordEvidenceIndex {
  schema: typeof WORD_EVIDENCE_SCHEMA;
  identity: string;
  sourceHash: string;
  lines: VirtualJsonLines;
  view: TextResource;
  hasOriginalFields: boolean;
}

export function wordEvidenceIdentity(graphArtifact: string, route: WordEvidenceRoute, { alias, limits }: WordReadingRequest): string {
  return createHash('sha256').update(JSON.stringify([WORD_EVIDENCE_SCHEMA, alias, graphArtifact, route, limits])).digest('hex');
}

export async function writeWordEvidence(graph: WordGraph, graphArtifact: string, route: WordEvidenceRoute,
  reading: WordReadingRequest, outputDir: string, maxBytes: number, signal?: AbortSignal): Promise<WordEvidenceResult> {
  const options = wordReadingOptions(reading);
  const projection = projectWordEvidence(graph, route, options);
  const writer = new ArtifactPackWriter(outputDir, 'wordjson', maxBytes);
  try {
    const lines = storeVirtualJsonLines(projection.value, maxBytes, bytes => writer.append(bytes), signal);
    const chunks = writer.finish();
    const view = projection.summary();
    view.references = view.references.filter(reference => reference.scope === 'document');
    addWordSourceAlerts(view, graph, reading.format, route, options.uri);
    const index: WordEvidenceIndex = { schema: WORD_EVIDENCE_SCHEMA, identity: wordEvidenceIdentity(graphArtifact, route, reading),
      sourceHash: String(reading.format === 'doc' ? graph.source?.originalSha256 : graph.source?.sha256),
      lines, view, hasOriginalFields: hasOriginalFieldEquations(graph) };
    const bytes = Buffer.from(JSON.stringify(index));
    if (bytes.length > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word evidence index exceeds its artifact limit.');
    const sha256 = createHash('sha256').update(bytes).digest('hex'), file = `${sha256}.json`;
    await writeFile(join(outputDir, file), bytes, { flag: 'wx', mode: 0o600 });
    return { manifest: { file, bytes: bytes.length, sha256 }, chunks, knownLoss: view.semanticQuality === 'known-loss' };
  } finally { writer.close(); }
}

export async function publishWordEvidence(registry: ResourceRegistry, state: ResourceState, directory: string,
  built: WordEvidenceResult, signal?: AbortSignal): Promise<string> {
  const publish = (file: WordBuiltFile, suffix: string) => {
    aborted(signal);
    const validFile = suffix === 'wordjson' ? /^pack-\d+\.wordjson$/.test(file.file) : file.file === `${file.sha256}.${suffix}`;
    if (!validFile || !/^[a-f0-9]{64}$/.test(file.sha256)) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word evidence artifact name.');
    }
    return registry.putFile(state, directory, file.file, file.sha256, suffix);
  };
  await eachBounded(built.chunks, FILE_TASKS, async file => { await publish(file, 'wordjson'); });
  return publish(built.manifest, 'json');
}
