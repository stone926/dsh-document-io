import type { DocumentResources } from '../document-resources.js';
import { prepareEmbeddedOfficeReferences } from '../office/embedded-office-resources.js';
import { isOpenPages, parsePageSelection, resolvePages } from '../view/pages.js';
import { readPresentationEvidence } from './presentation-evidence.js';
import { presentationPictures, readRegisteredImage } from './presentation-picture-storage.js';
import { SlideObjects, slidePictureRoute, sourceSlideRecord } from './pptx-resource-identity.js';
import { REPEATED_FIGURE_MAPPING } from './pptx-repeated-figures.js';
import { parseResourceUri } from '../resource-registry.js';
import { asText, fail, ref } from '../resource-projection-utils.js';
import { projectReading } from '../resource-projection.js';
import type { BoundResource, ExtractedStructure, ResourceState, TextResource } from '../resource-types.js';
import { storedImageRoute } from '../resource-uri.js';

type PresentationResources = Pick<DocumentResources, 'bind' | 'config' | 'ensureSlide' | 'ensureUnit' | 'registry' | 'service'>;

interface SlideExport {
  state: ResourceState;
  resource: TextResource;
  pages: readonly number[];
  images?: ReadonlyMap<string, Buffer>;
}

export function slideFigureExportReferences(view: TextResource, uri: (route: string) => string) {
  const references = [];
  for (const block of view.blocks ?? []) {
    if (block.mapping !== REPEATED_FIGURE_MAPPING) continue;
    for (const id of block.mergedBlockIds ?? []) {
      const route = slidePictureRoute(id);
      if (route) references.push({ ...ref(uri(route), `Figure ${id.split(':').at(-1)} embedded-asset`, 'image'),
        lines: [{ start: block.startLine, end: block.endLine }] });
    }
  }
  return references;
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
  const maximum = owner.config.maxDocumentPages;
  const request = typeof args.pages === 'string' ? parsePageSelection(args.pages, maximum) : args.pages!;
  if (isOpenPages(request) && request.from === 1) {
    const state = await owner.ensureUnit(bound, args.signal);
    const resource = asText(state.resources['reading.txt']);
    owner.registry.verify(resource);
    const count = state.sourcePageCount;
    if (count == null) fail('PAGE_MAPPING_UNAVAILABLE', 'The source presentation did not provide a slide count.');
    const pages = Array.from({ length: count }, (_, index) => index + 1);
    const raw = needsRecords ? await readPresentationEvidence(owner.registry, state, resource, args.signal) as ExtractedStructure : undefined;
    return { state, pages, resource: selectedView(resource, raw && records(raw, pages)) };
  }
  const count = isOpenPages(request)
    ? bound.state.sourcePageCount ?? (await owner.ensureSlide(bound, request.from, args.signal)).sourcePageCount
    : undefined;
  const pages = resolvePages(request, count ?? undefined, maximum);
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
