import { objectCaption } from '../office/object-caption.js';
import { emptyVectorImage, VML_SHAPES, VML_WORD_NAMESPACE, vmlStyle } from './word-vml.js';
import { simpleShape, vmlWordArt } from './word-simple-shapes.js';
import { vmlLayout } from './word-vml-layout.js';
import { inkTransform } from '../office/ink.js';
import { WPS, wordCanvas, wordShapeId } from './word-canvas.js';
import { shapeGraph } from '../office/shape-graph.js';
import { child, get } from '../pptx/pptx-xml.js';
import { isWord } from './word-package.js';
import { DRAWING_NAMESPACES, MARKUP_COMPATIBILITY, VML_NAMESPACE } from './word-graph-builder.js';
import type { Attributes, BuildIssue, BuildObject, BuildRepresentation, DrawingReader, StoryState, WalkContext, WordGraphBuilder } from './word-graph-builder.js';
import { attr, eachNode, clarkName, plainAttr, someNode } from './word-xml.js';
import type { XmlNode } from './word-xml.js';
import { signFrame, type SignFrame } from './word-picture-sign.js';
import { previewName } from '../office/object-caption.js';
import { wholePictureFrame, wordPictureCrop, wordPictureCropContext } from './word-picture-crop.js';
import type { WordPictureTransform } from './word-types.js';

const SHAPE_NAMESPACES: ReadonlySet<string> = new Set([
  WPS,
  'http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main',
]);
const CHART_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/chart', 'http://purl.oclc.org/ooxml/drawingml/chart',
  'http://schemas.microsoft.com/office/drawing/2014/chartex',
]);
const DIAGRAM_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/diagram', 'http://purl.oclc.org/ooxml/drawingml/diagram',
]);
const WORD_DRAWING_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', 'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing',
]);
const DECORATIVE_NAMESPACE = 'http://schemas.microsoft.com/office/drawing/2017/decorative';
const DRAWING_SHAPES = new Set(['wsp', 'sp', 'cxnSp']);
const ABSOLUTE_POSITION = /(?:^|;)\s*position\s*:\s*absolute\s*(?:;|$)/i;
const EMU_PER_POINT = 12700;

function isHorizontalRule(widthPoints: number, heightPoints: number): boolean {
  return Number.isFinite(widthPoints) && widthPoints >= 72 && heightPoints > 0 && heightPoints <= 1;
}

function isVmlRule(drawing: XmlNode): boolean {
  const rectangle = drawing.children.find(node => node.ns === VML_NAMESPACE && node.local === 'rect');
  if (!rectangle) return false;
  const properties = vmlStyle(rectangle);
  const points = (key: string) => Number(/^(\d+(?:\.\d+)?|\.\d+)pt$/u.exec(properties.get(key) ?? '')?.[1]);
  const zIndex = Number(properties.get('z-index'));
  return properties.get('position') === 'absolute' && Number.isSafeInteger(zIndex) && zIndex < 0
    && Number(properties.get('rotation') ?? 0) === 0
    && Number(properties.get('mso-width-percent') ?? 0) === 0 && Number(properties.get('mso-height-percent') ?? 0) === 0
    && isHorizontalRule(points('width'), points('height'));
}

function paragraphAnchor(drawing: XmlNode): 'drawingml-wrap-none' | 'drawingml-wrap-top-bottom' | 'vml-wrap-none' | undefined {
  if (isWord(drawing, 'drawing')) {
    const frames = drawing.children.filter(node => WORD_DRAWING_NAMESPACES.has(node.ns) && ['anchor', 'inline'].includes(node.local));
    const frame = frames[0];
    if (frames.length !== 1 || frame?.local !== 'anchor') return;
    const wraps = frame.children.filter(node => node.ns === frame.ns && node.local.startsWith('wrap'));
    if (wraps.length === 1 && wraps[0]!.local === 'wrapNone') return 'drawingml-wrap-none';
    if (wraps.length === 1 && wraps[0]!.local === 'wrapTopAndBottom') return 'drawingml-wrap-top-bottom';
  } else if (isWord(drawing, 'pict')) {
    const shapes = drawing.children.filter(node => node.ns === VML_NAMESPACE && (VML_SHAPES.has(node.local) || node.local === 'group'));
    const shape = shapes[0];
    if (shapes.length !== 1 || !shape || !VML_SHAPES.has(shape.local)) return;
    const style = vmlStyle(shape), wrapStyle = style.get('mso-wrap-style');
    if (style.get('position') !== 'absolute' || (wrapStyle !== undefined && wrapStyle !== 'none')) return;
    const wraps = shape.children.filter(node => node.ns === VML_WORD_NAMESPACE && node.local === 'wrap');
    if (wraps.length === 1 && plainAttr(wraps[0]!, 'type') === 'none') return 'vml-wrap-none';
  }
}

function floatingLayout(builder: WordGraphBuilder, parent: BuildObject | null) {
  let owner: BuildObject | null | undefined = parent;
  while (owner && owner.kind !== 'paragraph') owner = owner.parentId === null ? undefined : builder.byId.get(owner.parentId);
  if (owner) return { kind: 'floating', anchorParagraphId: owner.sourceId, mapping: 'source-paragraph-anchor', absolutePosition: 'unverified' };
}

function carriesDrawingContent(node: XmlNode): boolean {
  return Boolean(attr(node, 'title')?.trim() || attr(node, 'descr')?.trim() || attr(node, 'alt')?.trim()
    || attr(node, 'href')?.trim() || node.local === 'textpath' || node.local === 'hlinkClick' || node.local === 'hlinkHover'
    || node.local === 't' && node.text.trim());
}

function drawingDecoration(drawing: XmlNode, elements: readonly XmlNode[]): 'source-flag' | 'behind-text-rule' | undefined {
  if (elements.some(carriesDrawingContent)) return;
  const fallback = drawing.parent;
  if (fallback?.ns === MARKUP_COMPATIBILITY && fallback.local === 'Fallback') {
    if (fallback.children.length !== 1 || fallback.parent?.children.some(branch =>
      branch !== fallback && someNode(branch, carriesDrawingContent))) return;
  }

  const flag = elements.find(node => node.ns === DECORATIVE_NAMESPACE && node.local === 'decorative'
    && ['docPr', 'cNvPr'].includes(node.parent?.parent?.parent?.local ?? ''));
  if (flag) return /^(?:1|true)$/u.test(plainAttr(flag, 'val') ?? '') ? 'source-flag' : undefined;
  if (isVmlRule(drawing)) return 'behind-text-rule';

  const anchor = elements.find(node => WORD_DRAWING_NAMESPACES.has(node.ns) && node.local === 'anchor');
  if (!anchor || !/^(?:1|true)$/u.test(plainAttr(anchor, 'behindDoc') ?? '')) return;
  const anchorChild = (local: string) => anchor.children.find(node => node.ns === anchor.ns && node.local === local);
  const extent = anchorChild('extent');
  if (!extent || !anchorChild('wrapNone')) return;
  const width = Number(plainAttr(extent, 'cx')), height = Number(plainAttr(extent, 'cy'));
  const geometry = elements.find(node => SHAPE_NAMESPACES.has(node.ns) && node.local === 'prstGeom');
  const transform = elements.find(node => SHAPE_NAMESPACES.has(node.ns) && node.local === 'xfrm');
  if (geometry && plainAttr(geometry, 'prst') === 'rect' && (!transform || Number(plainAttr(transform, 'rot') ?? 0) === 0)
    && Number.isSafeInteger(width) && Number.isSafeInteger(height) && isHorizontalRule(width / EMU_PER_POINT, height / EMU_PER_POINT)) {
    return 'behind-text-rule';
  }
}

function pictureOwner(node: XmlNode, container: XmlNode) {
  for (let parent = node.parent; parent && parent !== container; parent = parent.parent) {
    if (parent.local === 'pic' || parent.ns === VML_NAMESPACE && VML_SHAPES.has(parent.local)) return parent;
  }
  return container;
}

function pictureDescriptions(element: XmlNode, elements: XmlNode[], images: XmlNode[]) {
  const declarations = new Map<XmlNode, XmlNode[]>();
  const owners = new Map<XmlNode, number>();
  const scope = (node: XmlNode) => images.length === 1 ? element : pictureOwner(node, element);
  for (const node of elements) {
    if (!['docPr', 'cNvPr', 'imagedata'].includes(node.local) && !(node.ns === VML_NAMESPACE && VML_SHAPES.has(node.local))) continue;
    const owner = node.ns === VML_NAMESPACE && VML_SHAPES.has(node.local) && images.length > 1 ? node : scope(node);
    const sources = declarations.get(owner) ?? [];
    sources.push(node);
    declarations.set(owner, sources);
  }
  for (const image of images) {
    const owner = scope(image);
    owners.set(owner, (owners.get(owner) ?? 0) + 1);
  }
  return (image: XmlNode) => {
    const owner = scope(image);
    if (owners.get(owner) !== 1) return {};
    const sources = declarations.get(owner) ?? [];
    const first = (key: string) => {
      const values = sources.map(node => attr(node, key)?.trim()).filter(Boolean);
      return values.find(value => objectCaption(value)) ?? values[0];
    };
    const altText = first('descr') ?? first('alt'), title = first('title'), shapeName = first('name');
    return { ...(altText && { altText }), ...(title && { title }), ...(shapeName && { shapeName }) };
  };
}

// A blank spacer needs both layout and pixel evidence. Do not classify
// larger backgrounds, linked shapes or compound graphics by size alone.
function smallInlinePicture(elements: XmlNode[]) {
  const extent = elements.find(n => n.local === 'extent' && n.parent?.local === 'inline' && WORD_DRAWING_NAMESPACES.has(n.ns));
  if (!extent || !['cx', 'cy'].every(key => {
    const n = Number(plainAttr(extent, key));
    return Number.isSafeInteger(n) && n > 0 && n <= 12 * EMU_PER_POINT;
  })) return false;
  return !elements.some(node => carriesDrawingContent(node) || ['ln', 'effectLst', 'effectDag', 'txbxContent', 'contentPart',
    'solidFill', 'gradFill', 'pattFill', 'grpSp', 'graphicFrame'].includes(node.local) || node.local === 'blip' && node.children.length > 0);
}

export interface ImageJob extends WordPictureTransform {
  smallInline?: true;
  frame?: ReturnType<typeof wholePictureFrame>;
  signFrame?: SignFrame;
  object: BuildObject; part: string;
  key: 'preview' | 'image';
  representation: BuildRepresentation; issue: BuildIssue;
}

export interface EmbeddedEvidence {
  record: Attributes;
  part?: string;
  issue: BuildIssue;
}

export interface EmbeddedJob { object: BuildObject; evidence: EmbeddedEvidence[]; representation: BuildRepresentation; preview?: ImageJob }
export interface ChartJob { object: BuildObject; part: string }
export interface DiagramJob { object: BuildObject; part: string }

function accountedCanvas(canvas: NonNullable<ReturnType<typeof wordCanvas>['canvas']>, elements: readonly XmlNode[]) {
  const ids = new Set(canvas.nodes.map(n => n.id));
  if (ids.size !== canvas.nodes.length || canvas.nodes.some(n => n.id <= 0 || !n.geometry)
    || canvas.connectors.some(edge => !edge.start || !edge.end)) return false;
  if (elements.some(n => n.local === 'wsp' && (!wordShapeId(n) || child(n, n.ns, 'linkedTxbx'))
    || ['object', 'contentPart', 'custGeom', 'pic', 'blip', 'OLEObject'].includes(n.local) || carriesDrawingContent(n))) return false;
  for (const edge of canvas.connectors) {
    const id = Number(edge.sourceObject.slice('shape-'.length));
    if (!(id > 0) || ids.has(id)) return false;
    ids.add(id);
  }
  return !shapeGraph(canvas.nodes, canvas.connectors).unresolved.length;
}

// A saved alternate can be a better visual representation than reflowing a
// canvas. Use only a single self-contained sibling with the same text runs.
function canvasPreview(element: XmlNode): XmlNode | undefined {
  const choice = element.parent, alternate = choice?.parent;
  if (choice?.ns !== MARKUP_COMPATIBILITY || choice.local !== 'Choice' || choice.children.length !== 1
    || alternate?.ns !== MARKUP_COMPATIBILITY || alternate.local !== 'AlternateContent') return;
  const fallback = alternate.children.find(n => n.ns === MARKUP_COMPATIBILITY && n.local === 'Fallback');
  const pict = fallback?.children[0];
  if (fallback?.children.length !== 1 || !pict || !isWord(pict, 'pict')
    || someNode(pict, node => ['imagedata', 'OLEObject', 'object', 'blip', 'hyperlink', 'instrText', 'altChunk'].includes(node.local))) return;
  const runs = (node: XmlNode) => {
    const texts: string[] = [];
    eachNode(node, child => { if (isWord(child, 't')) texts.push(child.text); });
    return texts;
  };
  const source = runs(element), preview = runs(pict);
  return source.length && source.length === preview.length && source.every((text, i) => text === preview[i]) ? pict : undefined;
}

const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';

function inkAlternate(element: XmlNode) {
  const fallback = element.parent;
  const alternate = fallback?.parent;
  if (fallback?.ns !== MARKUP_COMPATIBILITY || fallback.local !== 'Fallback' || fallback.children.length !== 1
    || alternate?.ns !== MARKUP_COMPATIBILITY || alternate.local !== 'AlternateContent') return;
  const matches: XmlNode[] = [];
  for (const node of alternate.children) {
    if (node.ns !== MARKUP_COMPATIBILITY || node.local !== 'Choice') continue;
    eachNode(node, child => { if (child.ns === W14 && child.local === 'contentPart') matches.push(child); });
  }
  if (matches.length === 1) return matches[0];
}

export class WordDrawings implements DrawingReader {
  readonly inkJobs: { object: BuildObject; part: string; relationshipId: string; transform: ReturnType<typeof inkTransform> }[] = [];
  readonly imageJobs: ImageJob[] = [];
  readonly embeddedJobs: EmbeddedJob[] = [];
  readonly chartJobs: ChartJob[] = [];
  readonly diagramJobs: DiagramJob[] = [];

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
    crops: ReadonlyMap<XmlNode, XmlNode[]>, smallInline = false): ImageJob | undefined {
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
    const job: ImageJob = { object, part: target as string, key, ...transform, ...(smallInline && { smallInline: true as const }),
      representation: builder.representation(object, undefined, {}),
      issue: builder.issue(object, 'STATIC_IMAGE_UNAVAILABLE', 'Saved image is not safely decodable by the static image backend.') };
    if (!transform.crop && !transform.fillRect && typeof info.relationshipType === 'string' && /\/image$/u.test(info.relationshipType)) {
      job.frame = wholePictureFrame(element, info.relationshipId, key === 'preview');
    }
    this.imageJobs.push(job);
    return job;
  }

  private remainder(builder: WordGraphBuilder, element: XmlNode, elements: readonly XmlNode[], carried: readonly XmlNode[],
    story: StoryState, parent: BuildObject | null, ctx: WalkContext, placements?: ReadonlyMap<XmlNode, BuildObject>): boolean {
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
      if (kind === undefined || (kind === 'vector-shape' || kind === 'chart' || kind === 'diagram') && carriers.has(node)) continue;
      let nested = false;
      for (let at: XmlNode | undefined = node; at && !nested; at = at.parent) nested = roots.has(at);
      if (nested) continue;
      roots.add(node);
      residuals.push({ kind, tag: clarkName(node), locator: builder.locator(node) });
    }
    if (!residuals.length) return false;
    const standalone = carried.length === 0 && residuals.length === 1 && residuals[0]!.kind === 'vector-shape'
      && !elements.some(node => node.local === 'OLEObject');
    const decoration = standalone ? drawingDecoration(element, elements) : undefined;
    const simple = standalone && decoration !== 'source-flag' && !ctx.excluded && simpleShape(element, carriesDrawingContent);
    if (simple) {
      const object = builder.object(element, 'drawing', story, builder.fieldParent(story, parent), {
        tag: clarkName(element), disposition: 'represented', drawingKind: 'primitive', drawingLocator: builder.locator(element),
        ...(decoration && { drawingDecoration: decoration }),
        floating: elements.some(node => node.local === 'anchor' && WORD_DRAWING_NAMESPACES.has(node.ns)
          || node.ns === VML_NAMESPACE && ABSOLUTE_POSITION.test(plainAttr(node, 'style') ?? '')),
      }, true);
      this.opaquePlacement(builder, object, element, parent);
      if (simple.arrow && paragraphAnchor(element) === 'drawingml-wrap-none') object.attributes.arrow = simple.arrow;
      builder.representation(object, simple.label);
      return true;
    }
    const wordArt = standalone && !ctx.excluded && vmlWordArt(element);
    if (wordArt) {
      const object = builder.object(element, 'drawing', story, builder.fieldParent(story, parent), {
        tag: clarkName(element), disposition: 'represented', drawingKind: 'wordart', drawingLocator: builder.locator(element),
        ...(wordArt.watermark && { drawingDecoration: 'watermark' }),
        ...(wordArt.alt && { alt: wordArt.alt }),
        floating: elements.some(node => node.ns === VML_NAMESPACE && ABSOLUTE_POSITION.test(plainAttr(node, 'style') ?? '')),
      }, true);
      this.opaquePlacement(builder, object, element, parent);
      builder.representation(object, wordArt.text);
      return true;
    }
    const { canvas, layout: sketch } = wordCanvas(elements);
    const object = builder.drawing(element, story, builder.fieldParent(story, parent), ctx, null);
    this.opaquePlacement(builder, object, element, parent);
    const preview = canvas && canvasPreview(element);
    const layout = !canvas && !ctx.excluded && (sketch ?? (placements && vmlLayout(element, object, placements)));
    const represented = residuals.every(r => r.kind === 'vector-shape')
      && (layout && !layout.partial || canvas && accountedCanvas(canvas, elements));
    if (represented) {
      if (!object.attributes.excludedFromDefault) object.attributes.disposition = 'represented';
      builder.issue(object, 'DRAWING_LAYOUT_NOT_RECONSTRUCTED',
        'Shape records are projected in the drawing reading. Exact placement remains in the source.');
    } else builder.issue(object, 'DRAWING_CONTENT_UNSUPPORTED', canvas || layout
      ? 'Drawing labels and available geometry are projected. Some shapes or connections need visual verification.'
      : 'Independent visual content is only partially represented. Available images and textbox text are retained separately.');
    if (layout) object.attributes.vectorLayout = layout;
    Object.assign(object.attributes, {
      ...(canvas && { canvas }), ...(preview && { canvasPreview: builder.locator(preview) }), drawingResiduals: residuals, drawingLocator: builder.locator(element), ...(decoration && { drawingDecoration: decoration }),
    });
    return true;
  }

  private opaquePlacement(builder: WordGraphBuilder, object: BuildObject, element: XmlNode, parent: BuildObject | null): void {
    const basis = paragraphAnchor(element);
    const layout = basis && floatingLayout(builder, parent);
    if (layout) object.attributes.layout = { ...layout, wrapping: basis === 'drawingml-wrap-top-bottom' ? 'top-and-bottom' : 'none', basis };
  }

  drawing(builder: WordGraphBuilder, element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void {
    const elements: XmlNode[] = [];
    this.selected(builder, element, elements);
    const hiddenDrawing = elements.some(node =>
      ((node.local === 'docPr' || node.local === 'cNvPr') && ['1', 'true'].includes(attr(node, 'hidden') ?? ''))
      || (node.ns === VML_NAMESPACE && /(?:^|;)\s*(?:visibility\s*:\s*hidden|display\s*:\s*none)\b/iu.test(plainAttr(node, 'style') ?? '')),
    );
    const drawCtx = hiddenDrawing ? { ...ctx, excluded: true } : ctx;
    const boxes = elements.filter(node => isWord(node, 'txbxContent'));
    const images = elements.filter(node => (node.local === 'blip' || node.local === 'imagedata')
      && DRAWING_NAMESPACES.has(node.ns) && !emptyVectorImage(node));
    const embedded = elements.filter(node => node.local === 'OLEObject' && DRAWING_NAMESPACES.has(node.ns));
    const crops = wordPictureCropContext(elements);
    const disposition = drawCtx.excluded ? 'excluded' : 'unresolved';
    if (embedded.length) {
      const hostTitle = elements
        .filter(node => node.local === 'docPr' || node.local === 'cNvPr')
        .map(node => attr(node, 'title')?.trim() || attr(node, 'descr')?.trim() || attr(node, 'name')?.trim())
        .find(Boolean)
        ?.replace(/[\u0000-\u001f\u007f]+/gu, ' ')
        .trim()
        .slice(0, 120) || undefined;
      const records = embedded.map(node => ({ ...builder.targetInfo(node), progId: attr(node, 'ProgID') ?? null,
        objectId: attr(node, 'ObjectID') ?? null, type: attr(node, 'Type') ?? null,
        ...(/^icon$/iu.test(attr(node, 'DrawAspect') ?? '') && { icon: true }),
        ...(hostTitle ? { hostTitle } : {}) }));
      const object = builder.object(element, 'object', story, builder.fieldParent(story, parent),
        { disposition, excludedFromDefault: drawCtx.excluded, ...(hiddenDrawing ? { hidden: true } : {}), style: drawCtx.style, objects: records }, true);
      const image = images[0], shape = image?.parent;
      const job = image && this.imageAsset(builder, object, image, 'preview', crops);
      const id = get(shape, 'id');
      const layout = isWord(element, 'pict') && previewName(records[0]?.progId) === 'Word drawing'
        ? floatingLayout(builder, parent) : undefined;
      if (job && layout && shape) job.signFrame = signFrame(shape, layout.anchorParagraphId);
      const bound = job?.frame === 'upright' && !boxes.length && images.length === 1 && embedded.length === 1
        && (isWord(element, 'object') || job.signFrame) && shape?.ns === VML_NAMESPACE && shape.local === 'shape'
        && shape.parent === element && embedded[0]!.parent === element && id && attr(embedded[0], 'ShapeID') === id
        && attr(embedded[0], 'Type') === 'Embed'
        && elements.every(n => n === shape || n.ns !== VML_NAMESPACE || !VML_SHAPES.has(n.local));
      if (!drawCtx.excluded) this.embedded(builder, object, records, bound ? job : undefined);
      for (const box of boxes) {
        const anchor = builder.textboxAnchor(box, story, parent, drawCtx);
        if (hiddenDrawing) anchor.attributes.hidden = true;
      }
      this.remainder(builder, element, elements, [...boxes, ...images], story, parent, drawCtx);
      return;
    }
    const placements = new Map<XmlNode, BuildObject>();
    if (images.length) {
      const details = pictureDescriptions(element, elements, images);
      const smallInline = images.length === 1 && !hiddenDrawing && smallInlinePicture(elements) && !inkAlternate(element);
      for (const image of images) {
        let floating = false;
        for (let owner = image.parent; owner && owner !== element && !floating; owner = owner.parent) {
          floating = WORD_DRAWING_NAMESPACES.has(owner.ns) && owner.local === 'anchor'
            || owner.ns === VML_NAMESPACE && ABSOLUTE_POSITION.test(plainAttr(owner, 'style') ?? '');
        }
        const pictureLayout = floating ? floatingLayout(builder, parent) : undefined;
        const object = builder.object(image, 'picture', story, builder.fieldParent(story, parent),
          { ...builder.targetInfo(image), disposition, excludedFromDefault: drawCtx.excluded, ...(hiddenDrawing ? { hidden: true } : {}), ...details(image), drawingLocator: builder.locator(element),
            ...(pictureLayout ? { layout: pictureLayout } : {}) }, true);
        this.imageAsset(builder, object, image, 'image', crops, smallInline);
        placements.set(image, object);
        const ink = images.length === 1 && !drawCtx.excluded && inkAlternate(element);
        if (ink) {
          const info = builder.targetInfo(ink);
          if (!info.external && typeof info.target === 'string' && typeof info.relationshipId === 'string'
            && typeof info.relationshipType === 'string' && /\/(?:customXml|ink)$/u.test(info.relationshipType)) {
            this.inkJobs.push({ object, part: info.target, relationshipId: info.relationshipId, transform: inkTransform(ink) });
          }
        }
        builder.issue(object, 'DRAWING_LAYOUT_NOT_RECONSTRUCTED',
          'Saved previews retain source pixels and crop. Effects and drawing placement remain in the drawing evidence.');
      }
    }
    const linkedTxbxNodes = elements.filter(node => node.local === 'linkedTxbx' && SHAPE_NAMESPACES.has(node.ns));
    if (boxes.length || linkedTxbxNodes.length) {
      const floating = elements.some(node => node.local === 'anchor' && DRAWING_NAMESPACES.has(node.ns)
        || node.ns === VML_NAMESPACE && ABSOLUTE_POSITION.test(plainAttr(node, 'style') ?? ''));
      const layout = floating && floatingLayout(builder, parent);
      for (const box of boxes) {
        const txbxParent = box.parent?.local === 'txbx' && SHAPE_NAMESPACES.has(box.parent.ns) ? box.parent : undefined;
        const chainId = txbxParent ? plainAttr(txbxParent, 'id')?.trim() : undefined;
        const chain = chainId ? { id: chainId, seq: 0 } : undefined;
        const anchor = builder.textboxAnchor(box, story, parent, drawCtx, chain);
        placements.set(box, anchor);
        if (txbxParent?.parent?.local === 'wsp') anchor.attributes.canvasId = wordShapeId(txbxParent.parent);
        anchor.attributes.drawingLocator = builder.locator(element);
        if (hiddenDrawing) anchor.attributes.hidden = true;
        if (layout) anchor.attributes.layout = layout;
        builder.issue(anchor, 'DRAWING_LAYOUT_NOT_RECONSTRUCTED',
          'Textbox content is retained as a story; surrounding shape and absolute placement are not reconstructed.');
      }
      for (const linked of linkedTxbxNodes) {
        const chainId = plainAttr(linked, 'id')?.trim();
        const seqRaw = plainAttr(linked, 'seq')?.trim();
        const seq = seqRaw !== undefined && /^\d+$/u.test(seqRaw) ? Number(seqRaw) : 1;
        if (!chainId) continue;
        const anchor = builder.linkedTextboxAnchor(linked, story, parent, drawCtx, chainId, seq);
        anchor.attributes.drawingLocator = builder.locator(element);
        if (hiddenDrawing) anchor.attributes.hidden = true;
        if (layout) anchor.attributes.layout = layout;
      }
    }
    if (images.length && boxes.length) {
      builder.issue(builder.objects[builder.objects.length - 1]!, 'DRAWING_COMPOSITION_UNRESOLVED',
        'Image/textbox composition is source ordered; absolute layout is not reconstructed.');
    }
    const charts = elements.filter(node => CHART_NAMESPACES.has(node.ns) && node.local === 'chart');
    const diagrams = elements.filter(node => DIAGRAM_NAMESPACES.has(node.ns) && node.local === 'relIds');
    const resolvedStructured: XmlNode[] = [];
    for (const chart of charts) {
      const info = builder.targetInfo(chart);
      const target = typeof info.target === 'string' && !info.external && builder.pkg.partMap.has(info.target) ? info.target : undefined;
      if (!target || !target.toLowerCase().endsWith('.xml')) continue;
      builder.usedParts.add(target);
      const object = builder.object(chart, 'drawing', story, builder.fieldParent(story, parent), {
        ...info, drawingKind: 'chart', drawingLocator: builder.locator(element),
        disposition, excludedFromDefault: ctx.excluded,
      }, true);
      this.opaquePlacement(builder, object, element, parent);
      if (!ctx.excluded) this.chartJobs.push({ object, part: target });
      resolvedStructured.push(chart);
    }
    for (const diagram of diagrams) {
      const info = builder.targetInfo(diagram);
      const target = typeof info.target === 'string' && !info.external && builder.pkg.partMap.has(info.target) ? info.target : undefined;
      if (!target || !target.toLowerCase().endsWith('.xml')) continue;
      builder.usedParts.add(target);
      const object = builder.object(diagram, 'drawing', story, builder.fieldParent(story, parent), {
        ...info, drawingKind: 'diagram', drawingLocator: builder.locator(element),
        disposition, excludedFromDefault: ctx.excluded,
      }, true);
      this.opaquePlacement(builder, object, element, parent);
      if (!ctx.excluded) this.diagramJobs.push({ object, part: target });
      resolvedStructured.push(diagram);
    }
    const residual = this.remainder(builder, element, elements, [...boxes, ...linkedTxbxNodes, ...images, ...resolvedStructured],
      story, parent, drawCtx, placements);
    if (!images.length && !boxes.length && !linkedTxbxNodes.length && !resolvedStructured.length && !residual) {
      // Empty <w:pict/> or VML <v:shapetype> template definitions (like SVG <defs>) render nothing.
      const nonRenderingPict = isWord(element, 'pict')
        && element.children.every(node => node.ns === VML_NAMESPACE && node.local === 'shapetype')
        && !someNode(element, node => Boolean(node.text.trim() || node.tail.trim()));
      if (nonRenderingPict) return;
      const object = builder.drawing(element, story, parent, ctx, 'DRAWING_UNSUPPORTED', 'Drawing has no supported static image or textbox representation.');
      this.opaquePlacement(builder, object, element, parent);
    }
  }

  private embedded(builder: WordGraphBuilder, object: BuildObject, records: Attributes[], preview?: ImageJob): void {
    const evidence = records.map(record => {
      const target = record.target, local = !record.external && typeof target === 'string' && builder.pkg.partMap.has(target);
      if (local) builder.usedParts.add(target);
      return { record, ...(local && { part: target }), issue: builder.issue(object, 'EMBEDDED_OBJECT_UNINTERPRETED', '') };
    });
    this.embeddedJobs.push({ object, evidence, representation: builder.representation(object), preview });
  }
}
