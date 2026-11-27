import { randomUUID } from 'node:crypto';
import { mkdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { addressedDigest } from './addressed-files.js';
import { readArtifact } from './cache.js';
import { DocumentError } from './errors.js';
import { hash } from './resource-registry.js';
import type { BoundResource, ImageResource, ResourceState } from './resource-types.js';
import { isPngOf } from './word-preview.js';
import type { WordImageSource, WordStoredFile } from './word-reader-types.js';
import type { WordResources } from './word-resources.js';
import { hasSourceXml } from './word-source-xml.js';
import type { WordGraph, WordObject, WordPreviewPlan } from './word-types.js';

function unavailable(message: string, reason: string): never {
  throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', message, { stage: 'render', reason });
}

export function wordPackageArtifact(graph: WordGraph): string | undefined {
  const origin = graph.source?.origin;
  if (origin === 'original') return 'source.bin';
  const converted = origin === 'normalized' ? (graph.normalization as { sourceArtifact?: unknown } | undefined)?.sourceArtifact : undefined;
  return typeof converted === 'string' ? converted : undefined;
}

export class WordSourceEvidence {
  constructor(private readonly owner: WordResources) {}
  private get service() { return this.owner.service; }
  private get registry() { return this.owner.registry; }

  async package(state: ResourceState, graph: WordGraph): Promise<WordStoredFile | undefined> {
    const artifact = wordPackageArtifact(graph);
    return artifact ? this.registry.storedFile(state, artifact) : undefined;
  }

  async sourceXml(state: ResourceState, graph: WordGraph, objects: readonly WordObject[], signal?: AbortSignal): Promise<Map<string, string>> {
    const found = new Map<string, string>(), targets = objects.filter(hasSourceXml);
    const stored = targets.length ? await this.package(state, graph) : undefined;
    if (!stored) return found;
    const xml = await this.service.wordReader.sourceXml(stored, targets, signal);
    for (const [index, object] of targets.entries()) {
      const text = xml[index];
      if (text !== undefined) found.set(object.sourceId, text);
    }
    return found;
  }

  async parts(state: ResourceState, graph: WordGraph, names: readonly string[], signal?: AbortSignal): Promise<{ sha256?: string; bytes: Map<string, Buffer> }> {
    const bytes = new Map<string, Buffer>(), unique = [...new Set(names)];
    const stored = unique.length ? await this.package(state, graph) : undefined;
    if (!stored) return { bytes };
    const found = await this.service.wordReader.parts(stored, unique, signal);
    for (const [index, name] of unique.entries()) if (found[index]) bytes.set(name, found[index]);
    return { sha256: stored.sha256, bytes };
  }

  async preview(bound: BoundResource, state: ResourceState, graph: WordGraph, asset: ImageResource): Promise<ImageResource> {
    const plan = asset.wordPreview, width = asset.metadata?.width, height = asset.metadata?.height;
    if (!plan || !width || !height) return unavailable('A verified static preview is unavailable; read the object recovery resource.', 'word-preview-unavailable');
    const key = hash(JSON.stringify([plan.sha256, plan.bytes, plan.backend, width, height]));
    const artifact = state.word?.previews?.[key] ?? await this.owner.owner.flights.run(`${state.mount}:word-preview:${key}`, async signal => {
      const png = await this.pixels(state, graph, plan, width, height, signal);
      const stored = await this.registry.putBytes(state, png, 'png');
      await this.owner.current(bound, 'preview-publish', signal);
      const published = await this.registry.locked(state.mount, current => {
        if (current.word) (current.word.previews ??= {})[key] ??= stored;
        return current;
      }, signal);
      return published.word?.previews?.[key] ?? stored;
    }, bound.args.signal);
    return { ...asset, artifact, imageHash: addressedDigest(artifact) };
  }

  private fieldPicture(graph: WordGraph, fieldId: string): Buffer {
    const entries = (graph.legacy as { fieldEvidence?: { entries?: { sourceId?: unknown; picture?: { payloadBase64?: unknown } }[] } } | undefined)?.fieldEvidence?.entries;
    const payload = entries?.find(entry => entry.sourceId === fieldId)?.picture?.payloadBase64;
    if (typeof payload !== 'string') return unavailable('The original field no longer holds its cached picture.', 'word-preview-source-missing');
    return Buffer.from(payload, 'base64');
  }

  private async pixels(state: ResourceState, graph: WordGraph, plan: WordPreviewPlan, width: number, height: number, signal: AbortSignal): Promise<Buffer> {
    let image: WordImageSource;
    if (plan.part !== undefined) {
      const stored = await this.package(state, graph);
      if (!stored) return unavailable('The package of the saved image is not stored.', 'word-preview-source-missing');
      image = { package: stored, part: plan.part };
    } else image = { bytes: this.fieldPicture(graph, plan.field!) };
    const reader = this.service.wordReader;
    if (plan.backend === 'sharp') return reader.preview({ image, bytes: plan.bytes, sha256: plan.sha256, width, height }, signal);
    const bytes = 'bytes' in image ? Buffer.from(image.bytes) : (await reader.parts(image.package, [image.part], signal))[0];
    if (!bytes || bytes.length !== plan.bytes || hash(bytes) !== plan.sha256) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The saved image differs from the one its source graph records.', { stage: 'render' });
    }
    return this.rendered(bytes, width, height, signal);
  }

  private async rendered(image: Buffer, width: number, height: number, signal: AbortSignal): Promise<Buffer> {
    const { service } = this;
    await service.ready;
    const directory = join(service.root, 'jobs', randomUUID());
    await mkdir(directory, { mode: 0o700 });
    try {
      const source = join(directory, 'image.bin'), outputDir = join(directory, 'output');
      await mkdir(outputDir, { mode: 0o700 });
      await writeFile(source, image, { flag: 'wx', mode: 0o600 });
      const result = await service.worker.request('word_image', { source, format: 'docx', outputDir, config: service.config },
        { signal, timeoutMs: service.config.parseTimeoutMs });
      const png = await readArtifact(outputDir, result.artifacts?.image, service.config.maxImageBytes);
      if (result.width !== width || result.height !== height || !isPngOf(png, width, height)) {
        throw new DocumentError('DOCUMENT_RENDER_FAILED', 'The rendered preview does not have the dimensions its source graph states.', { stage: 'render', reason: 'word-preview-plan-mismatch' });
      }
      return png;
    } finally { if (!service.worker.cleanupFailure) await rm(directory, { recursive: true, force: true }); }
  }
}
