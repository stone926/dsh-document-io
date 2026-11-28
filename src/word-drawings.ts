import { isWord } from './word-package.js';
import { DRAWING_NAMESPACES, MARKUP_COMPATIBILITY, VML_NAMESPACE } from './word-graph-builder.js';
import type { Attributes, BuildIssue, BuildObject, BuildRepresentation, DrawingReader, StoryState, WalkContext, WordGraphBuilder } from './word-graph-builder.js';
import { attr, clarkName, plainAttr } from './word-xml.js';
import type { XmlNode } from './word-xml.js';
import { wordPictureCrop, wordPictureCropContext } from './word-picture-crop.js';
import type { WordPictureTransform } from './word-types.js';

const SHAPE_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  'http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main',
]);
const CHART_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/chart', 'http://purl.oclc.org/ooxml/drawingml/chart',
]);
const DIAGRAM_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/diagram', 'http://purl.oclc.org/ooxml/drawingml/diagram',
]);
const VML_SHAPES = new Set(['shape', 'line', 'arc', 'curve', 'polyline', 'oval', 'rect', 'roundrect']);
const DRAWING_SHAPES = new Set(['wsp', 'sp', 'cxnSp']);
const ABSOLUTE_POSITION = /(?:^|;)\s*position\s*:\s*absolute\s*(?:;|$)/i;

export interface ImageJob extends WordPictureTransform {
  object: BuildObject; part: string;
  key: 'preview' | 'image';
  representation: BuildRepresentation; issue: BuildIssue;
}

export interface EmbeddedEvidence {
  record: Attributes;
  part?: string;
  issue: BuildIssue;
}

export interface EmbeddedJob { object: BuildObject; evidence: EmbeddedEvidence[]; representation: BuildRepresentation }

export class WordDrawings implements DrawingReader {
  readonly imageJobs: ImageJob[] = [];
  readonly embeddedJobs: EmbeddedJob[] = [];

  private selected(builder: WordGraphBuilder, element: XmlNode, out: XmlNode[]): void {
    if (element.ns === MARKUP_COMPATIBILITY && element.local === 'AlternateContent') {
      const branch = builder.selectBranch(element);
      if (branch) for (const child of branch.children) this.selected(builder, child, out);
      else out.push(element);
      return;
    }
    out.push(element);
    if (isWord(element, 'txbxContent')) return;
    for (const child of element.children) this.selected(builder, child, out);
  }

  private imageAsset(builder: WordGraphBuilder, object: BuildObject, element: XmlNode, key: 'preview' | 'image',
    crops: ReadonlyMap<XmlNode, XmlNode[]>): void {
    const info = builder.targetInfo(element), target = info.target;
    if (info.external || !target || info.relationshipStatus === 'missing') {
      builder.issue(object, 'IMAGE_EXTERNAL_OR_MISSING', 'Image relationship cannot provide safe local pixels; no external target was fetched.');
      return;
    }
    builder.usedParts.add(target as string);
    const transform = wordPictureCrop(element, crops);
    if (transform === null) {
      builder.issue(object, 'STATIC_IMAGE_UNAVAILABLE', 'Saved image has an invalid source crop.').details = { failureReason: 'word-image-crop-invalid' };
      return;
    }
    object.attributes[key] = null;
    this.imageJobs.push({ object, part: target as string, key, ...transform, representation: builder.representation(object, undefined, {}),
      issue: builder.issue(object, 'STATIC_IMAGE_UNAVAILABLE', 'Saved image is not safely decodable by the static image backend.') });
  }

  private remainder(builder: WordGraphBuilder, element: XmlNode, elements: readonly XmlNode[], carried: readonly XmlNode[],
    story: StoryState, parent: BuildObject | null, ctx: WalkContext): boolean {
    const carriers = new Set<XmlNode>();
    for (const supported of carried) for (let at: XmlNode | undefined = supported; at; at = at.parent) carriers.add(at);
    const roots = new Set<XmlNode>(), residuals: Attributes[] = [];
    for (const node of elements) {
      let kind: string | undefined;
      if (node.ns === VML_NAMESPACE && VML_SHAPES.has(node.local)) kind = 'vector-shape';
      else if (SHAPE_NAMESPACES.has(node.ns) && DRAWING_SHAPES.has(node.local)) kind = 'vector-shape';
      else if (CHART_NAMESPACES.has(node.ns) && node.local === 'chart') kind = 'chart';
      else if (DIAGRAM_NAMESPACES.has(node.ns) && node.local === 'relIds') kind = 'diagram';
      else if (node.ns === MARKUP_COMPATIBILITY && node.local === 'AlternateContent') kind = 'compatibility-unknown';
      if (kind === undefined || kind === 'vector-shape' && carriers.has(node)) continue;
      let nested = false;
      for (let at: XmlNode | undefined = node; at && !nested; at = at.parent) nested = roots.has(at);
      if (nested) continue;
      roots.add(node);
      residuals.push({ kind, tag: clarkName(node), locator: builder.locator(node) });
    }
    if (!residuals.length) return false;
    const object = builder.opaque(element, story, builder.fieldParent(story, parent), ctx, 'DRAWING_CONTENT_UNSUPPORTED',
      'Independent drawing shapes, connectors, chart/diagram content or unresolved compatibility content have no reading representation; supported pictures and textbox text are retained separately.');
    Object.assign(object.attributes, { drawingResiduals: residuals, drawingLocator: builder.locator(element) });
    return true;
  }

  drawing(builder: WordGraphBuilder, element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void {
    const elements: XmlNode[] = [];
    this.selected(builder, element, elements);
    const boxes = elements.filter(node => isWord(node, 'txbxContent'));
    const images = elements.filter(node => (node.local === 'blip' || node.local === 'imagedata') && DRAWING_NAMESPACES.has(node.ns));
    const embedded = elements.filter(node => node.local === 'OLEObject' && DRAWING_NAMESPACES.has(node.ns));
    const crops = wordPictureCropContext(elements);
    const disposition = ctx.excluded ? 'excluded' : 'unresolved';
    if (embedded.length) {
      const records = embedded.map(node => ({ ...builder.targetInfo(node), progId: attr(node, 'ProgID') ?? null,
        objectId: attr(node, 'ObjectID') ?? null, type: attr(node, 'Type') ?? null }));
      const object = builder.object(element, 'object', story, builder.fieldParent(story, parent),
        { disposition, excludedFromDefault: ctx.excluded, style: ctx.style, objects: records }, true);
      if (images.length) this.imageAsset(builder, object, images[0]!, 'preview', crops);
      if (!ctx.excluded) this.embedded(builder, object, records);
      for (const box of boxes) builder.textboxAnchor(box, story, parent, ctx);
      this.remainder(builder, element, elements, [...boxes, ...images], story, parent, ctx);
      return;
    }
    if (images.length) {
      const altText = elements.filter(node => node.local === 'docPr' || node.local === 'cNvPr')
        .map(node => attr(node, 'descr') || attr(node, 'title')).filter(Boolean).join(' ');
      for (const image of images) {
        const object = builder.object(image, 'picture', story, builder.fieldParent(story, parent),
          { ...builder.targetInfo(image), disposition, excludedFromDefault: ctx.excluded, altText, drawingLocator: builder.locator(element) }, true);
        this.imageAsset(builder, object, image, 'image', crops);
        builder.issue(object, 'DRAWING_LAYOUT_NOT_RECONSTRUCTED',
          'Saved previews retain source pixels and crop. Effects and drawing placement remain in the drawing evidence.');
      }
    }
    if (boxes.length) {
      const floating = elements.some(node => node.local === 'anchor' && DRAWING_NAMESPACES.has(node.ns)
        || node.ns === VML_NAMESPACE && ABSOLUTE_POSITION.test(plainAttr(node, 'style') ?? ''));
      let owner: BuildObject | null | undefined = parent;
      while (owner && owner.kind !== 'paragraph') owner = owner.parentId === null ? undefined : builder.byId.get(owner.parentId);
      for (const box of boxes) {
        const anchor = builder.textboxAnchor(box, story, parent, ctx);
        anchor.attributes.drawingLocator = builder.locator(element);
        if (floating && owner) {
          anchor.attributes.layout = { kind: 'floating', anchorParagraphId: owner.sourceId, mapping: 'source-paragraph-anchor', absolutePosition: 'unverified' };
        }
        builder.issue(anchor, 'DRAWING_LAYOUT_NOT_RECONSTRUCTED',
          'Textbox content is retained as a story; surrounding shape and absolute placement are not reconstructed.');
      }
    }
    if (images.length && boxes.length) {
      builder.issue(builder.objects[builder.objects.length - 1]!, 'DRAWING_COMPOSITION_UNRESOLVED',
        'Image/textbox composition is source ordered; absolute layout is not reconstructed.');
    }
    const residual = this.remainder(builder, element, elements, [...boxes, ...images], story, parent, ctx);
    if (!images.length && !boxes.length && !residual) {
      builder.opaque(element, story, parent, ctx, 'DRAWING_UNSUPPORTED', 'Drawing has no supported static image or textbox representation.');
    }
  }

  private embedded(builder: WordGraphBuilder, object: BuildObject, records: Attributes[]): void {
    const evidence = records.map(record => {
      const target = record.target, local = !record.external && typeof target === 'string' && builder.pkg.partMap.has(target);
      if (local) builder.usedParts.add(target);
      return { record, ...(local && { part: target }), issue: builder.issue(object, 'EMBEDDED_OBJECT_UNINTERPRETED', '') };
    });
    this.embeddedJobs.push({ object, evidence, representation: builder.representation(object) });
  }
}
