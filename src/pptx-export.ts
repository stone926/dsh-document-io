import { addressedDigest, addressedName } from './addressed-files.js';
import type { DocumentResources } from './document-resources.js';
import { prepareEmbeddedOfficeReferences } from './embedded-office-resources.js';
import { aborted } from './errors.js';
import { parsePages } from './export-options.js';
import { imageExtension } from './image-delivery.js';
import { preparedPictures } from './picture-resources.js';
import { SlideObjects, sourceSlideRecord } from './pptx-resource-identity.js';
import { hash, parseResourceUri } from './resource-registry.js';
import { asText, fail } from './resource-projection-utils.js';
import { projectReading } from './resource-projection.js';
import type { BoundResource, ExtractedStructure, ResourceState, TextResource } from './resource-types.js';

type PresentationResources = Pick<DocumentResources, 'bind' | 'config' | 'ensureSlide' | 'ensureUnit' | 'registry' | 'service'>;

interface SlideExport {
  state: ResourceState;
  resource: TextResource;
  pages: readonly number[];
  images?: ReadonlyMap<string, Buffer>;
}

function selectedView(view: TextResource, raw: unknown): TextResource {
  return { lines: view.lines, references: view.references, alerts: view.alerts,
    representation: 'source-slide-reading-v4',
    ...(raw !== undefined && { raw: { schemaVersion: 4, representation: 'selected-slide-records', slides: raw } }),
  };
}

function records(view: TextResource, pages: readonly number[], identities?: SlideObjects) {
  const raw = view.raw as ExtractedStructure;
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
    return { state, pages, resource: selectedView(resource, needsRecords ? records(resource, pages) : undefined) };
  }
  const pages = parsePages(args.pages, owner.config.maxDocumentPages)!;
  if (pages.length === 1) {
    const page = pages[0]!;
    const state = await owner.ensureSlide(bound, page, args.signal);
    const resource = asText(state.resources[`slides/${page}/reading.txt`]);
    owner.registry.verify(resource);
    return { state, pages, resource: selectedView(resource, needsRecords ? [resource.raw] : undefined) };
  }
  const parsed = await owner.service.derive('parse', { ...args, page: undefined, slidePages: pages,
    parserFingerprint: bound.state.recipe.backend ?? undefined });
  const pictures = preparedPictures(parsed.artifacts);
  const images = new Map<string, Buffer>(), names = new Map<Buffer, string>();
  for (const picture of pictures) if (picture.image) {
    let name = names.get(picture.image);
    if (!name) {
      name = addressedName(picture.image, imageExtension(picture.mimeType ?? 'image/png'));
      names.set(picture.image, name);
      images.set(name, picture.image);
    }
    picture.artifact = name;
    picture.imageHash = addressedDigest(name);
  }
  const embedded = await prepareEmbeddedOfficeReferences(owner, bound, parsed, args.signal);
  const projection = projectReading(owner, bound.state, parsed, pictures, '', undefined, embedded);
  const state = { ...bound.state, resources: Object.fromEntries(projection.resources) };
  return { state, pages, images, resource: selectedView(projection.view,
    needsRecords ? records(projection.view, pages, projection.slideObjects) : undefined) };
}

export async function slideExportImage(owner: Pick<DocumentResources, 'registry'>, state: ResourceState, uri: string,
  images: ReadonlyMap<string, Buffer> | undefined, signal?: AbortSignal) {
  const { mount, route } = parseResourceUri(uri);
  if (mount !== (state.alias ?? state.mount)) return;
  const source = state.resources[route];
  if (source?.type !== 'image' || source.evidenceKind !== 'embedded-asset' || !source.artifact) return;
  owner.registry.verify(source);
  const image = images?.get(source.artifact) ?? await owner.registry.bytes(state, source.artifact);
  aborted(signal);
  if (hash(image) !== source.imageHash) fail('RESOURCE_REPRODUCTION_MISMATCH', 'Published image bytes do not match their digest.');
  return { image, mimeType: source.metadata?.mimeType ?? 'image/png', evidenceKind: source.evidenceKind };
}
