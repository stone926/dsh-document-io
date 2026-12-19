import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { addressedDigest } from '../addressed-files.js';
import { readArtifact } from '../cache.js';
import { DocumentError, aborted } from '../errors.js';
import { windowsMetafileBackend } from '../office/office-gdiplus.js';
import { crossPlatformMetafileBackend } from '../office/office-metafile-svg.js';
import { inspectOriginalImage } from '../image/original-image.js';
import { hash } from '../resource-registry.js';
import type { BoundResource, ImageResource, ResourceState } from '../resource-types.js';
import { isPngOf, verifyWordImageSource } from './word-preview.js';
import type { WordImageSource, WordStoredFile } from './word-reader-types.js';
import type { WordResources } from './word-resources.js';
import { hasSourceXml } from './word-source-xml.js';
import type { WordEmbeddedDocumentInfo, WordGraph, WordObject, WordPreviewPlan } from './word-types.js';
import type { WorkerRequestData } from '../worker-types.js';

function unavailable(message: string, reason: string): never {
  throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', message, { stage: 'render', reason });
}

export type WordEvidenceSource = Pick<WordGraph, 'source'> & { normalization?: unknown; legacy?: unknown };

export function wordPackageArtifact(evidence: WordEvidenceSource): string | undefined {
  const origin = evidence.source?.origin;
  if (origin === 'original') return 'source.bin';
  const converted = origin === 'normalized' ? (evidence.normalization as { sourceArtifact?: unknown } | undefined)?.sourceArtifact : undefined;
  return typeof converted === 'string' ? converted : undefined;
}

export class WordSourceEvidence {
  constructor(private readonly owner: WordResources) {}
  private get service() { return this.owner.service; }
  private get registry() { return this.owner.registry; }

  async package(state: ResourceState, source: WordEvidenceSource): Promise<WordStoredFile | undefined> {
    const artifact = wordPackageArtifact(source);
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
    if (graph.source?.origin === 'original-binary') {
      const needed = new Set(unique);
      for (const object of graph.objects) {
        const doc = object.attributes.embeddedDocument as WordEmbeddedDocumentInfo | undefined;
        if (!doc || !needed.delete(doc.part)) continue;
        aborted(signal);
        const data = await this.registry.bytes(state, doc.sha256 + '.bin');
        if (data.length !== doc.bytes || hash(data) !== doc.sha256) {
          throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Embedded Word document data has changed.');
        }
        bytes.set(doc.part, data);
      }
      return { sha256: state.source.sourceHash, bytes };
    }
    const stored = unique.length ? await this.package(state, graph) : undefined;
    if (!stored) return { bytes };
    const found = await this.service.wordReader.parts(stored, unique, signal);
    for (const [index, name] of unique.entries()) if (found[index]) bytes.set(name, found[index]);
    return { sha256: stored.sha256, bytes };
  }

  async preview(bound: BoundResource, state: ResourceState, evidence: WordEvidenceSource, asset: ImageResource): Promise<ImageResource> {
    const plan = asset.wordPreview, width = asset.metadata?.width, height = asset.metadata?.height;
    if (!plan || !width || !height) return unavailable('A verified static preview is unavailable; read the object recovery resource.', 'word-preview-unavailable');
    const backendVersion = plan.backend === 'windows-gdiplus' ? (windowsMetafileBackend ?? null)
      : plan.backend === 'metafile-svg' ? crossPlatformMetafileBackend : null;
    const key = hash(JSON.stringify([plan.sha256, plan.bytes, plan.backend, backendVersion, width, height, plan.crop ?? null, plan.fillRect ?? null]));
    const artifact = state.word?.previews?.[key] ?? await this.owner.owner.flights.run(`${state.mount}:word-preview:${key}`, async signal => {
      const png = await this.pixels(state, evidence, plan, width, height, signal);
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

  async original(state: ResourceState, evidence: WordEvidenceSource, asset: ImageResource, signal?: AbortSignal) {
    const plan = asset.wordPreview, mimeType = plan?.originalMediaType;
    const { config } = this.service;
    if (!plan || !mimeType || plan.crop || plan.fillRect || plan.bytes > config.maxImageBytes) return undefined;
    const source = await this.previewSource(state, evidence, plan);
    const image = await this.sourceBytes(source, signal);
    verifyWordImageSource(image, plan);
    const original = inspectOriginalImage(image, config, mimeType);
    if (!original || original.width !== asset.metadata?.width || original.height !== asset.metadata.height) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The saved image format or dimensions differ from its source plan.', { stage: 'render' });
    }
    return { image, mimeType, width: original.width, height: original.height };
  }

  private fieldPicture(evidence: WordEvidenceSource, fieldId: string): Buffer {
    const entries = (evidence.legacy as { fieldEvidence?: { entries?: { sourceId?: unknown; picture?: { payloadBase64?: unknown } }[] } } | undefined)?.fieldEvidence?.entries;
    const payload = entries?.find(entry => entry.sourceId === fieldId)?.picture?.payloadBase64;
    if (typeof payload !== 'string') return unavailable('The original field no longer holds its cached picture.', 'word-preview-source-missing');
    return Buffer.from(payload, 'base64');
  }

  private async previewSource(state: ResourceState, evidence: WordEvidenceSource, plan: WordPreviewPlan): Promise<WordImageSource> {
    if (plan.part !== undefined) {
      if (evidence.source?.origin === 'original-binary') {
        if (plan.part !== plan.sha256 + '.bin') return unavailable('The binary image locator is invalid.', 'word-preview-source-missing');
        return { bytes: await this.registry.bytes(state, plan.part) };
      }
      const stored = await this.package(state, evidence);
      if (!stored) return unavailable('The package of the saved image is not stored.', 'word-preview-source-missing');
      return { package: stored, part: plan.part };
    }
    return { bytes: this.fieldPicture(evidence, plan.field!) };
  }

  private async sourceBytes(image: WordImageSource, signal?: AbortSignal): Promise<Buffer> {
    const bytes = 'bytes' in image ? Buffer.from(image.bytes.buffer, image.bytes.byteOffset, image.bytes.byteLength)
      : (await this.service.wordReader.parts(image.package, [image.part], signal))[0];
    if (!bytes) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The saved image differs from the one its source graph records.', { stage: 'render' });
    }
    return bytes;
  }

  private async pixels(state: ResourceState, evidence: WordEvidenceSource, plan: WordPreviewPlan, width: number, height: number, signal: AbortSignal): Promise<Buffer> {
    const image = await this.previewSource(state, evidence, plan);
    const target = { bytes: plan.bytes, sha256: plan.sha256, backend: plan.backend, width, height,
      ...(plan.crop && { crop: plan.crop }), ...(plan.fillRect && { fillRect: plan.fillRect }) };
    if (plan.backend !== 'windows-gdiplus') return this.service.wordReader.preview({ image, ...target }, signal);
    return this.renderMetafile(await this.sourceBytes(image, signal), target, signal);
  }

  private async renderMetafile(bytes: Buffer, imagePlan: NonNullable<WorkerRequestData['imagePlan']>, signal: AbortSignal): Promise<Buffer> {
    const { officeWorker, config, ready, root } = this.service;
    await ready;
    aborted(signal);
    const jobs = join(root, 'jobs');
    await mkdir(jobs, { recursive: true, mode: 0o700 });
    const directory = await mkdtemp(join(jobs, 'metafile-'));
    try {
      const source = join(directory, 'image.bin'), outputDir = join(directory, 'output');
      await mkdir(outputDir, { mode: 0o700 });
      await writeFile(source, bytes, { flag: 'wx', mode: 0o600, signal });
      const result = await officeWorker.request('render_static_image', { source, outputDir, imagePlan, format: 'docx' },
        { signal, timeoutMs: config.totalTimeoutMs });
      const { width, height } = imagePlan;
      if (result.artifacts?.image !== 'image.png' || result.width !== width || result.height !== height) {
        throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Office static image result does not match its source plan.', { stage: 'render' });
      }
      const png = await readArtifact(outputDir, result.artifacts.image, config.maxImageBytes);
      if (!isPngOf(png, width, height)) throw new DocumentError('DOCUMENT_RENDER_FAILED', 'Office static image pixels do not match their plan.', { stage: 'render' });
      return png;
    } catch (error) {
      aborted(signal);
      throw error;
    } finally { if (!officeWorker.cleanupFailure) await rm(directory, { recursive: true, force: true }); }
  }
}
