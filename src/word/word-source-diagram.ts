import { diagramCaption, drawingLayout, schematicReading } from './word-drawing-reading.js';
import { pictureCaption } from '../office/object-caption.js';
import { diagramSize, type DocDiagram } from '../doc/doc-drawing-geometry.js';
import { DocumentError } from '../errors.js';
import { hash } from '../resource-registry.js';
import { isPngOf } from '../office/office-static-png.js';
import type { WordResources } from './word-resources.js';
import type { BoundResource, ResourceState, ResourceRenderResult, ImageResource } from '../resource-types.js';
import { buildContext, content, excluded, previewAsset, reading, type Context } from './word-projection-core.js';
import { drawingLabelGroups } from './word-projection-model.js';
import type { WordGraph, WordObject, WordProjectionOptions } from './word-types.js';

function labels(object: WordObject, ctx: Context) {
  return drawingLabelGroups(ctx).byDrawingId.get(object.sourceId) ?? new Map<number, string>();
}

export function diagramLines(object: WordObject, ctx: Context) {
  const diagram = drawingLayout(object);
  if (!diagram) return;
  const names = new Map(labels(object, ctx));
  const items = !object.attributes.vectorLayout ? diagram.items : diagram.items.map(item => {
    if (!item.picture) return item;
    const image = ctx.routes.get(item.picture);
    if (!image || image.attributes.diagramOwner !== object.sourceId || image.attributes.canvasId !== item.id
      || excluded(image) || previewAsset(image, ctx)?.type !== 'image') {
      if (!names.has(item.id)) names.set(item.id, 'image unavailable');
      return { ...item, picture: undefined };
    }
    const caption = pictureCaption(image.attributes);
    if (caption && !names.has(item.id)) names.set(item.id, caption.kind + ' ' + caption.text);
    return item;
  });
  const output = schematicReading({ ...diagram, items }, names, ctx.width).lines;
  if (diagram.partial) output.push('[partial geometry · verify visually]');
  return output;
}

function equationFrame(storyId: string, text: string, ctx: Context) {
  const story = ctx.stories.get(storyId);
  if (story?.kind !== 'textbox' || story.rootIds.length !== 1 || story.attributes?.excludedFromDefault) return;
  const paragraph = ctx.objects.get(story.rootIds[0]!);
  if (paragraph?.kind !== 'paragraph' || excluded(paragraph)) return;
  const items = paragraph.childIds.map(id => ctx.objects.get(id)!).filter(o => !excluded(o) && o.kind === 'equation');
  if (items.length !== 1) return;
  const item = items[0]!, formula = reading(item, ctx);
  if (!formula || formula.kind !== 'latex' || formula.sourceCoverage === 'partial') return;
  const exact = '$' + content(formula) + '$';
  const prefix = text.slice(0, -exact.length);
  if (!text.endsWith(exact) || !/^[－−+\-]?$/u.test(prefix)) return;
  const asset = previewAsset(item, ctx);
  if (asset?.type === 'image') return { asset, prefix };
}

function diagramSource(graph: WordGraph, object: WordObject, options: WordProjectionOptions) {
  const ctx = buildContext(graph, options);
  const diagram = object.attributes.binaryDiagram as DocDiagram;
  const names = labels(object, ctx);
  const pictures = new Map<number, ImageResource>();
  const text = new Map<number, string>();
  let missing = 0;
  for (const item of diagram.items) {
    if (item.picture) {
      const child = ctx.routes.get(item.picture);
      const asset = child && child.kind === 'picture' && !excluded(child) && child.storyId === object.storyId &&
        child.attributes.drawingLocator === object.attributes.drawingLocator && child.attributes.canvasId === item.id
        && previewAsset(child, ctx);
      if (!asset || asset.type !== 'image') throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH',
        'Drawing frame and saved picture have different source identities.');
      pictures.set(item.id, asset);
    } else if (item.textBox) {
      const raw = names.get(item.id);
      const label = raw && diagramCaption(raw);
      if (label && label.length <= 120 && !/[\\$\u0000-\u0009\u000b-\u001f]|\[unknown symbol\]/u.test(label)) text.set(item.id, label);
      else {
        const frame = label && equationFrame(item.textBox, label, ctx);
        const box = item.bounds, margins = item.textInsets;
        if (frame && (!margins || Math.abs(box[2] - box[0]) > margins[0] + margins[2]
          && Math.abs(box[3] - box[1]) > margins[1] + margins[3])) {
          pictures.set(item.id, frame.asset);
          if (frame.prefix) text.set(item.id, frame.prefix);
        } else missing++;
      }
    }
  }
  return { diagram, pictures, text, missing };
}

type Pixels = { image: Buffer; width: number; height: number };

export async function renderSourceDiagram(resources: WordResources, bound: BoundResource, state: ResourceState,
  graph: WordGraph, object: WordObject, route: string,
  saved: (asset: ImageResource, signal: AbortSignal) => Promise<Pixels>): Promise<ResourceRenderResult> {
  const { service, registry, owner } = resources;
  const { diagram, text, pictures, missing } = diagramSource(graph, object, resources.options(state));
  const { width, height } = diagramSize(diagram, bound.args.dpi);
  const { maxImagePixels, maxImageBytes } = service.config;
  if (width * height > maxImagePixels) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'The requested drawing exceeds its image limits.', { stage: 'render' });
  }
  const key = hash(JSON.stringify(['doc-diagram', state.word?.graphArtifact, object.sourceId, width, height]));
  const stored = state.word?.previews?.[key];
  const image = stored ? await registry.bytes(state, stored) :
    await owner.flights.run(`${state.mount}:doc-diagram:${key}`, async signal => {
      let pixels = 0, bytes = 0;
      const frames = new Map<number, Pixels>();
      for (const [id, picture] of pictures) {
        const frame = await saved(picture, signal);
        pixels += frame.width * frame.height;
        bytes += frame.image.length;
        if (pixels > maxImagePixels || bytes > maxImageBytes) {
          throw new DocumentError('DOCUMENT_TOO_LARGE', 'Drawing frames exceed the image budget.');
        }
        frames.set(id, frame);
      }
      const png = await service.wordReader.diagram({ diagram, width, height, labels: text, pictures: frames }, signal);
      const artifact = await registry.putBytes(state, png, 'png');
      await resources.current(bound, 'doc-diagram-publish', signal);
      await registry.locked(state.mount, current => {
        if (current.word) (current.word.previews ??= {})[key] ??= artifact;
      }, signal);
      return png;
    }, bound.args.signal);
  if (!isPngOf(image, width, height)) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH',
    'Reconstructed drawing dimensions differ from the source plan.');
  await resources.current(bound, 'doc-diagram-return');
  const evidence = missing ? 'source schematic (partial labels, simplified styles)' : 'source schematic (simplified styles)';
  return {
    width, height, image, mimeType: 'image/png', renderer: 'officeart', warnings: [],
    pageKind: 'rendered-page', ...(bound.args.dpi && { dpi: bound.args.dpi }),
    source: owner.sourceDto(state), mount: state.mount, resourceUri: registry.uri(state.mount, route),
    representation: 'word-source-schematic', selectionLabel: `source schematic ${object.route}`,
    evidenceKind: 'isolated-drawing-render', label: { format: state.format, evidence }, alerts: [],
  };
}
