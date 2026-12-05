import type { DocumentResources } from './document-resources.js';
import { prepareEmbeddedOfficeReferences } from './embedded-office-resources.js';
import { parsePages } from './export-options.js';
import { readPresentationEvidence } from './presentation-evidence.js';
import { presentationPictures, readRegisteredImage } from './presentation-picture-storage.js';
import { SlideObjects, sourceSlideRecord } from './pptx-resource-identity.js';
import { parseResourceUri } from './resource-registry.js';
import { asText, fail } from './resource-projection-utils.js';
import { projectReading } from './resource-projection.js';
import type { BoundResource, ExtractedStructure, ResourceState, TextResource } from './resource-types.js';
import { storedImageRoute } from './resource-uri.js';

type PresentationResources = Pick<DocumentResources, 'bind' | 'config' | 'ensureSlide' | 'ensureUnit' | 'registry' | 'service'>;

interface SlideExport {
  state: ResourceState;
  resource: TextResource;
  pages: readonly number[];
  images?: ReadonlyMap<string, Buffer>;
}

function selectedView(view: TextResource, raw: unknown): TextResource {
  return { lines: view.lines, blocks: view.blocks, references: view.references, alerts: view.alerts,
    representation: 'source-slide-reading-v4',
    ...(raw !== undefined && { raw: { schemaVersion: 4, representation: 'selected-slide-records', slides: raw } }),
  };
}

function records(raw: ExtractedStructure, pages: readonly number[], identities?: SlideObjects) {
  const objects = identities ?? new SlideObjects(raw);
  return pages.map(page => sourceSlideRecord(raw, objects, page));
}

export async function prepareSlideExport(owner: PresentationResources, bound: BoundResource): Promise<SlideExport> {
  const { args } = bound, needsRecords = args.exportFormat === 'json';
  if (args.pages === 'all') {
    const state = await owner.ensureUnit(bound, args.signal);
    const resource = asText(state.resources['reading.txt']);
    owner.registry.verify(resource);
    const count = state.sourcePageCount;
    if (count == null) fail('PAGE_MAPPING_UNAVAILABLE', 'The source presentation did not provide a slide count.');
    const pages = Array.from({ length: count }, (_, index) => index + 1);
    const raw = needsRecords ? await readPresentationEvidence(owner.registry, state, resource, args.signal) as ExtractedStructure : undefined;
    return { state, pages, resource: selectedView(resource, raw && records(raw, pages)) };
  }
  const pages = parsePages(args.pages, owner.config.maxDocumentPages)!;
  if (pages.length === 1) {
    const page = pages[0]!;
    const state = await owner.ensureSlide(bound, page, args.signal);
    const resource = asText(state.resources[`slides/${page}/reading.txt`]);
    owner.registry.verify(resource);
    const raw = needsRecords ? [await readPresentationEvidence(owner.registry, state, resource, args.signal)] : undefined;
    return { state, pages, resource: selectedView(resource, raw) };
  }
  const parsed = await owner.service.derive('parse', { ...args, page: undefined, slidePages: pages,
    parserFingerprint: bound.state.recipe.backend ?? undefined });
  const { pictures, images } = await presentationPictures(parsed.artifacts, args.signal);
  const embedded = await prepareEmbeddedOfficeReferences(owner, bound, parsed, args.signal);
  const projection = projectReading(owner, bound.state, parsed, pictures, '', undefined, embedded);
  const state = { ...bound.state, resources: Object.fromEntries(projection.resources) };
  return { state, pages, images, resource: selectedView(projection.view,
    needsRecords ? records(projection.view.raw as ExtractedStructure, pages, projection.slideObjects) : undefined) };
}

export async function slideExportImage(owner: Pick<DocumentResources, 'registry'>, state: ResourceState, uri: string,
  images: ReadonlyMap<string, Buffer> | undefined, signal?: AbortSignal) {
  const { mount, route } = parseResourceUri(uri);
  if (mount !== (state.alias ?? state.mount)) return;
  const source = state.resources[storedImageRoute(state.resources, route)];
  if (source?.type !== 'image' || source.evidenceKind !== 'embedded-asset' || !source.artifact) return;
  owner.registry.verify(source);
  const image = await readRegisteredImage(owner.registry, state, source.artifact, source.imageHash, signal, images);
  return { image, mimeType: source.metadata?.mimeType ?? 'image/png', evidenceKind: source.evidenceKind };
}
