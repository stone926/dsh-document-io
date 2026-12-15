import { randomUUID } from 'node:crypto';
import { mkdir, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { eachBounded, FILE_TASKS } from '../bounded-tasks.js';
import { aborted, DocumentError } from '../errors.js';
import { numberedLineBytes } from '../reading-facts.js';
import { isImageResourceRoute } from '../resource-uri.js';
import type { BoundResource, ResourceState, TextResource } from '../resource-types.js';
import { tableContinuationPlan } from '../resource-window.js';
import { loadLines } from '../stored-lines.js';
import { WORD_VIEW_MAX_LINES } from './word-projector.js';
import { LARGE_WORD_PART_BYTES } from './word-package.js';
import type { WordBodyManifest } from './word-body-output.js';
import type { WordReadingRequest } from './word-reader-types.js';
import type { WordResources } from './word-resources.js';

type Window = { offset: number; limit: number; maxBytes: number };

export class WordBodyWindows {
  constructor(private readonly word: WordResources) {}

  private async ensure(bound: BoundResource, reading: WordReadingRequest): Promise<ResourceState | undefined> {
    const { registry, service, owner } = this.word;
    if (bound.state.word?.bodyIndex) return bound.state;
    if (bound.state.word?.bodyIndex === false || !service.wordReader.body) return;
    const partBytes = service.detectedFormats.get(bound.state.source.sourceHash)?.mainPartBytes;
    if (partBytes !== undefined && partBytes < LARGE_WORD_PART_BYTES) return;
    return owner.flights.run(`${bound.state.mount}:word-body`, async signal => {
      const state = await registry.load(bound.state.mount, signal);
      if (state.word?.bodyIndex) return state;
      if (state.word?.bodyIndex === false) return;
      const directory = join(service.root, 'jobs', randomUUID());
      await service.ready;
      await mkdir(directory, { recursive: true, mode: 0o700 });
      try {
        const source = await registry.storedFile(state, 'source.bin');
        const built = await service.wordReader.body!({ source, key: state.key, outputDir: directory, reading }, signal);
        if (!built) {
          await this.word.current(bound, 'body-route-publish', signal);
          return registry.locked(state.mount, current => {
            current.word ??= { generation: state.key, projections: {} };
            current.word.bodyIndex ??= false;
            return current.word.bodyIndex ? current : undefined;
          }, signal);
        }
        await eachBounded(built.chunks, FILE_TASKS, async file => {
          aborted(signal);
          await registry.putFile(state, directory, file.file, file.sha256, 'wordlines');
        });
        const file = built.manifest;
        const artifact = await registry.putFile(state, directory, file.file, file.sha256, 'json');
        await this.word.current(bound, 'body-index-publish', signal);
        return registry.locked(state.mount, current => {
          if (current.word?.bodyIndex) return current;
          current.word ??= { generation: state.key, projections: {} };
          current.word.bodyIndex = artifact;
          return current;
        }, signal);
      } finally {
        await rm(directory, { recursive: true, force: true });
      }
    }, bound.args.signal);
  }

  async read(bound: BoundResource, reading: WordReadingRequest, window?: Window) {
    const state = await this.ensure(bound, reading);
    if (!state) return;
    const { manifest, revision } = await this.manifest(state);
    const { registry } = this.word;
    const { totalLines, accounting, hasOriginalFields, ...view } = manifest.summary;
    if (!window && (totalLines > WORD_VIEW_MAX_LINES || manifest.textBytes > reading.limits.maxOutputBytes)) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word reading exceeds its byte or line budget.', { stage: 'project-word' });
    }
    const offset = window?.offset ?? 1;
    const load = (start: number, limit: number, maxBytes?: number) =>
      loadLines(registry, state, manifest.index, start, limit, bound.args.signal, maxBytes);
    const resource: TextResource = { ...view, type: 'text', sealed: true, lines: await load(offset, window?.limit ?? totalLines, window?.maxBytes) };
    if (window) {
      const plan = tableContinuationPlan(resource, offset, totalLines);
      const context: { number: number; text: string }[] = [];
      if (plan.lineNumbers.length) {
        const first = plan.lineNumbers[0]!;
        const spanCount = plan.lineNumbers.at(-1)! - first + 1;
        const loaded = await load(first, spanCount, 1024);
        let bytes = 0;
        for (const number of plan.lineNumbers) {
          const text = loaded[number - first];
          if (text === undefined) break;
          const line = { number, text };
          bytes += numberedLineBytes(line);
          if (context.length && bytes > 1024) break;
          context.push(line);
        }
      }
      resource.lineWindow = {
        start: offset,
        total: totalLines,
        context,
        ...(plan.merges?.length ? { merges: plan.merges } : {}),
      };
    }
    return { state, resource, revision, accounting, hasOriginalFields };
  }

  async preview(state: ResourceState, route: string) {
    if (state.format !== 'docx' || !state.word?.bodyIndex || !isImageResourceRoute(route)) return;
    const { manifest } = await this.manifest(state);
    const preview = manifest.previews?.[route];
    if (preview && (preview.type !== 'image' || preview.route !== route || !preview.wordPreview?.part)) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Word body preview does not match its package resource.');
    }
    return preview;
  }

  async headinglessLines(state: ResourceState) {
    if (!state.word?.bodyIndex) return;
    const { manifest: { summary } } = await this.manifest(state);
    return summary.blocks.some(block => block.heading) ? undefined : summary.totalLines;
  }

  private async manifest(state: ResourceState) {
    const revision = state.word?.bodyIndex;
    if (typeof revision !== 'string' || !/^[a-f0-9]{64}\.json$/.test(revision)) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Invalid Word body index identity.');
    const { registry } = this.word;
    const manifest = JSON.parse((await registry.bytes(state, revision)).toString('utf8')) as WordBodyManifest;
    if (manifest.schema !== 'word-body-lines-v1' || manifest.key !== state.key || manifest.sourceHash !== state.source.sourceHash
      || !Number.isSafeInteger(manifest.textBytes) || manifest.textBytes < 0 || manifest.index.total !== manifest.summary.totalLines) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Word body index does not match its source or line count.');
    }
    return { manifest, revision };
  }
}
