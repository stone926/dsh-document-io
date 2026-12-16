import { randomUUID } from 'node:crypto';
import { mkdir, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { aborted } from '../errors.js';
import { fail } from '../resource-projection-utils.js';
import type { BoundResource, ResourceState, TextResource } from '../resource-types.js';
import { loadVirtualJsonLines } from '../virtual-json-lines.js';
import type { JsonLineWindow } from '../virtual-json-lines.js';
import { publishWordEvidence, wordEvidenceIdentity, writeWordEvidence, WORD_EVIDENCE_SCHEMA } from './word-evidence-output.js';
import type { WordEvidenceIndex } from './word-evidence-output.js';
import type { WordResources } from './word-resources.js';
import type { WordEvidenceRoute } from './word-types.js';

interface PublishedEvidence {
  state: ResourceState;
  artifact: string;
  identity: string;
}

interface OpenEvidence extends PublishedEvidence { index: WordEvidenceIndex }

export function isWordEvidenceRoute(route: string): route is WordEvidenceRoute {
  return route === 'meta/ir.json' || route === 'meta/source-map.json';
}

export class WordEvidenceWindows {
  constructor(private readonly word: WordResources) {}

  private identity(state: ResourceState, route: WordEvidenceRoute): string {
    return wordEvidenceIdentity(state.word!.graphArtifact!, route, this.word.readingRequest(state));
  }

  private published(state: ResourceState, route: WordEvidenceRoute): PublishedEvidence | undefined {
    if (!state.word?.graphArtifact) return undefined;
    const identity = this.identity(state, route);
    const entry = state.word?.evidence?.[route];
    if (entry?.identity === identity) return { state, artifact: entry.artifact, identity };
    return undefined;
  }

  private async build(state: ResourceState, graphArtifact: string, route: WordEvidenceRoute, signal: AbortSignal): Promise<string> {
    const { registry, service } = this.word;
    const reading = this.word.readingRequest(state);
    const outputDir = join(service.root, 'jobs', randomUUID());
    await mkdir(outputDir, { recursive: true, mode: 0o700 });
    try {
      const result = service.wordReader.evidence
        ? await service.wordReader.evidence({ graph: await registry.storedFile(state, graphArtifact), sourceHash: state.source.sourceHash,
          outputDir, route, reading }, signal)
        : await writeWordEvidence(await this.word.graph(state, graphArtifact), graphArtifact, route, reading, outputDir, registry.maxBytes, signal);
      return await publishWordEvidence(registry, state, outputDir, result, signal);
    } finally {
      await rm(outputDir, { recursive: true, force: true });
    }
  }

  private async ensure(bound: BoundResource, route: WordEvidenceRoute): Promise<PublishedEvidence> {
    const state = await this.word.ensureGraph(bound, route);
    const saved = this.published(state, route);
    if (saved) return saved;
    const { registry, owner } = this.word;
    return owner.flights.run(`${state.mount}:word-evidence:${route}`, async signal => {
      const current = await registry.load(state.mount, signal);
      const published = this.published(current, route);
      if (published) return published;
      const graphArtifact = current.word?.graphArtifact;
      if (!graphArtifact) fail('RESOURCE_NOT_FOUND', 'Word source inventory is not available.');
      const identity = this.identity(current, route);
      const artifact = await this.build(current, graphArtifact, route, signal);
      await this.word.current(bound, 'evidence-publish', signal);
      return registry.locked(state.mount, value => {
        if (value.word?.graphArtifact !== graphArtifact || this.identity(value, route) !== identity) {
          fail('RESOURCE_SOURCE_CHANGED', 'The Word source representation changed while projecting; read this resource again.');
        }
        const entries = value.word!.evidence ??= {};
        if (entries[route]?.identity !== identity) entries[route] = { identity, artifact };
        return { state: value, artifact: entries[route]!.artifact, identity };
      }, signal);
    }, bound.args.signal);
  }

  async open(bound: BoundResource, route: WordEvidenceRoute): Promise<OpenEvidence> {
    const saved = await this.ensure(bound, route);
    const { registry } = this.word;
    if (!/^[0-9a-f]{64}\.json$/.test(saved.artifact)) fail('RESOURCE_REPRODUCTION_MISMATCH', 'The Word evidence index has an invalid artifact name.');
    const bytes = await registry.bytes(saved.state, saved.artifact);
    let index: WordEvidenceIndex;
    try { index = JSON.parse(bytes.toString()); }
    catch { fail('RESOURCE_REPRODUCTION_MISMATCH', 'The Word evidence index is invalid JSON.'); }
    if (!index || index.schema !== WORD_EVIDENCE_SCHEMA || index.identity !== saved.identity || index.sourceHash !== saved.state.source.sourceHash
        || !index.lines || index.view?.type !== 'text' || typeof index.hasOriginalFields !== 'boolean') {
      fail('RESOURCE_REPRODUCTION_MISMATCH', 'The persisted Word evidence index belongs to a different view.');
    }
    return { ...saved, index };
  }

  async read(opened: OpenEvidence, window: JsonLineWindow, signal?: AbortSignal): Promise<TextResource> {
    const { state, index } = opened;
    const { registry } = this.word;
    await registry.verifyBytes(state, state.word!.graphArtifact!);
    aborted(signal);
    const lines = await loadVirtualJsonLines(registry, state, index.lines, window, signal);
    return { ...index.view, lines, lineWindow: { start: window.offset, total: index.lines.total } };
  }
}
