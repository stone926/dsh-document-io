import type { WordObject } from '../word/word-types.js';
import { artBuffer, artChildren, artRecord, binaryPicture, binaryShapePreset, drawingConnectors, drawingFrame, drawingProperties,
  type ArtRecord, type ArtStream } from '../office/binary-art.js';
import { drawingSign } from './doc-drawing-marks.js';
import { MAX_DIAGRAM_SHAPES, docDiagram, pictureDiagram, standaloneLine, type DocDiagram, type GeometryShape } from './doc-drawing-geometry.js';
import type { BinaryBody, StreamRange } from './doc-binary-body.js';
import type { BinaryFormatting, DocFormatRun } from './doc-binary-formatting.js';
import { imageFailure, type BinaryImages } from './doc-binary-images.js';
import { storyPlc, type BinaryStories } from './doc-binary-stories.js';
import { DocFieldError } from './doc-fields-structures.js';
import { DocumentError } from '../errors.js';

interface Anchor { id: number; bounds: number[]; layer: number; positioning: number }
type Shape = GeometryShape & { source: string; offset: number };

export class BinaryDrawings {
  readonly wordPicture: boolean;
  private readonly pictureShapes: Shape[] = [];
  private readonly pictureAnchors = new Set<string>();
  private readonly pictureChildren: WordObject[] = [];
  private readonly diagrams: { drawing: WordObject; shapes: Shape[]; anchor: Anchor; children: WordObject[];
    plan: ReturnType<typeof docDiagram> }[] = [];
  readonly diagramLabels = new Set<string>();
  private picture?: WordObject;
  private readonly anchors = new Map<number, Anchor>();
  private readonly shapes = new Map<string, Shape[] | null>();
  private readonly rules = new Map<number, Buffer[]>();
  private readonly ids = new Map<string, Shape>();
  private readonly previews = new Map<WordObject, WordObject>();

  constructor(private readonly body: BinaryBody, format: BinaryFormatting,
    private readonly images: BinaryImages, private readonly stories: BinaryStories) {
    // Word.Picture.8 stores a single drawing as a document containing
    // independent anchors. Other Word documents may contain many canvases.
    this.wordPicture = body.source.file.rootClsid === '00020907-0000-0000-C000-000000000046';
    try {
      for (const layer of [0, 1]) {
        const spa = storyPlc(format, 40 + layer, 26);
        if (!spa) continue;
        const base = layer ? stories.start.headers : 0;
        const limit = layer ? stories.start.reserved : stories.start.footnotes;
        for (const [i, record] of spa.records.entries()) {
          const cp = base + spa.cp[i]!;
          if (cp >= limit || format.structures.code(cp) !== 8) continue;
          const id = record.readUInt32LE();
          const bounds = [4, 8, 12, 16].map(at => record.readInt32LE(at));
          this.anchors.set(cp, { id, layer, bounds, positioning: record.readUInt16LE(20) });
        }
      }
      if (!this.anchors.size) return;
      const [bytes, info] = format.structures.pair(50);
      const stream = artBuffer(bytes), group = artRecord(stream, 0);
      if (!group || group.kind !== 0xf000) return;
      for (const item of artChildren(stream, group)) if (item.kind === 0xf001) {
        for (const record of artChildren(stream, item)) this.images.store.register(stream, record, this.images.document);
      }
      // Each document drawing starts with a one-byte story selector.
      for (let at = group.end; at < stream.size;) {
        const layer = bytes[at]!, drawing = artRecord(stream, at + 1);
        if (layer > 1 || drawing?.kind !== 0xf002 || this.rules.has(layer)) break;
        const rules: Buffer[] = [];
        this.rules.set(layer, rules);
        for (const r of artChildren(stream, drawing)) {
          if (r.kind === 0xf003) this.group(stream, r, layer, info.offset);
          if (r.kind === 0xf005) for (const rule of artChildren(stream, r)) {
            if (rule.kind === 0xf012 && rule.end - rule.body === 24) rules.push(stream.read(rule.body, 24));
          }
        }
        at = drawing.end;
      }
    } catch (error) {
      if (!(error instanceof DocFieldError) && (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT')) throw error;
      this.shapes.clear();
    }
  }

  private group(stream: ArtStream, container: ArtRecord, layer: number, base: number,
    parent?: Shape, branch?: Shape[], depth = 0) {
    if (depth > 64) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word drawing groups exceed their nesting budget.');
    let group = parent;
    const incomplete = () => {
      const first = branch?.[0];
      if (first) first.props.invalidGeometry = true;
    };
    for (const entry of artChildren(stream, container)) {
      if (entry.kind === 0xf003) {
        this.group(stream, entry, layer, base, group, branch, depth + 1);
        continue;
      }
      if (entry.kind !== 0xf004) { incomplete(); continue; }
      const records = [...artChildren(stream, entry, 1024)];
      const shape = drawingProperties(stream, entry, records, true);
      if (!shape) { incomplete(); continue; }
      if (entry.flags !== 15 || container.flags !== 15 || records.some(r => r.kind === 0xf00a && (r.flags & 15) !== 2)) {
        shape.props.invalidGeometry = true;
      }
      const key = layer + ':' + shape.id;
      const item = { ...shape, offset: base + entry.body - 8, source: 'shape-' + shape.id, group: group?.id,
        bounds: drawingFrame(stream, records, false), frame: drawingFrame(stream, records, true),
        hidden: shape.hidden || !!group?.hidden };
      const earlier = this.ids.get(key);
      if (earlier) {
        earlier.props.invalidGeometry = true;
        incomplete();
        this.shapes.set(key, null);
        continue;
      }
      this.ids.set(key, item);
      if (shape.flags & 1) {
        group = item;
        if (depth === 0) continue;
        if (!branch) this.shapes.set(key, branch = []);
      }
      if (branch) branch.push(item);
      else this.shapes.set(key, [item]);
    }
  }

  async add(parent: WordObject, cp: number, range: StreamRange, run: DocFormatRun) {
    const anchor = this.anchors.get(cp);
    if (!anchor || !run.properties.some(p => Number(p.opcode) === 0x855 && p.value === 1)) return;
    const { layer, id: root } = anchor;
    const key = layer + ':' + root;
    const shapes = this.shapes.get(key);
    if (!shapes?.length) return;
    const picture = this.wordPicture && layer === 0;
    const objects: WordObject[] = [];
    const located = (kind: string, shape: Shape, partial = false) => {
      const item = this.body.object(kind, undefined, [range], cp, cp + 1, parent, { partial });
      item.locator.shape = { ...anchor, id: shape.id, anchorId: root, record: shape.offset, stream: this.body.source.tableName };
      Object.assign(item.attributes, { layout: { kind: 'floating', anchorParagraphId: parent.sourceId },
        drawingLocator: picture ? 'Word.Picture.8' : key, canvasId: shape.id, ...(shape.hidden && { hidden: true, excludedFromDefault: true }) });
      objects.push(item);
      return item;
    };
    const hasVisual = shapes.length > 1 || shapes.some(shape =>
      !this.stories.textboxes.has(layer + ':' + shape.id) && !binaryPicture(shape.props));
    let drawing: WordObject | undefined;
    if (picture) {
      if (!this.picture && shapes.some(s => !s.hidden)) {
        this.picture = located('drawing', shapes[0]!, true);
        this.picture.attributes.wordPicture = true;
      }
      this.pictureAnchors.add(parent.sourceId);
      for (const shape of shapes) this.pictureShapes.push(shape);
    } else if (hasVisual) drawing = located('drawing', shapes[0]!, true);
    for (const shape of shapes) {
      let textbox: WordObject | undefined;
      const story = this.stories.textboxes.get(layer + ':' + shape.id);
      if (story && !story.attributes?.anchorId) {
        const item = located('textbox', shape);
        item.attributes.storyRef = story.id;
        textbox = item;
        shape.textBox = story.id;
        Object.assign(story.attributes!, { anchorId: item.sourceId, ...(shape.hidden && { excludedFromDefault: true }) });
      }
      const picture = binaryPicture(shape.props);
      if (!picture) continue;
      const image = this.images.store.part(picture);
      const item = located('picture', shape, true);
      let reason: string | undefined;
      try {
        reason = image ? await this.images.save(item, { key: image, props: shape.props, locator: {
          kind: 'floating', stream: this.body.source.tableName, offset: shape.offset, shape: shape.id, bstore: picture } }) : 'unavailable';
      } catch (error) { reason = imageFailure(error); }
      if (!reason) shape.picture = item.route;
      if (!reason && textbox) this.previews.set(textbox, item);
      if (reason) this.body.issue('DOC_INLINE_OBJECT_UNMAPPED', 'Embedded drawing image is unavailable.', item, { reason });
    }
    if (picture) this.pictureChildren.push(...objects);
    if (drawing) {
      const plan = docDiagram(anchor.bounds, shapes);
      for (const item of plan?.items ?? []) if (item.textBox && !item.picture) this.diagramLabels.add(item.textBox);
      this.diagrams.push({ drawing, shapes, anchor, children: objects, plan });
    }
    return objects;
  }

  private describe(drawing: WordObject, shapes: Shape[], layer: number, anchor?: Anchor) {
    const { ids, connectors } = drawingConnectors(shapes, this.rules.get(layer) ?? []);
    if (connectors.length) drawing.attributes.canvas = {
      nodes: shapes.filter(s => !s.hidden && !(s.flags & 1) && !ids.has(s.id))
        .map(s => ({ sourceObject: s.source, id: s.id, group: s.group, geometry: binaryShapePreset(s.type) })), connectors,
    };
    drawing.attributes.sourceShapes = shapes.map(s => ({ id: s.id, type: s.type, offset: s.offset, group: s.group,
      flags: s.flags, bounds: s.bounds, frame: s.frame, fillType: s.props.values.get(0x180), fillBlip: s.props.values.get(0x186) }));
    const stroke = anchor && shapes.length === 1 && !connectors.length && standaloneLine(anchor.bounds, shapes[0]!);
    if (stroke && anchor) {
      const attrs = drawing.attributes;
      attrs.drawingKind = 'primitive';
      attrs.floating = true;
      if (!attrs.excludedFromDefault) attrs.disposition = 'represented';
      // MS-DOC Spa: column-relative x, paragraph-relative y, no wrapping.
      if (stroke.gap && (anchor.positioning & 0x1fe) === (2 << 1 | 2 << 3 | 3 << 5)) {
        attrs.arrow = { symbol: stroke.gap, x: anchor.bounds[0], y: anchor.bounds[1], length: anchor.bounds[2]! - anchor.bounds[0]! };
      }
      this.body.reading(drawing, 'text', stroke.text, false, { backend: 'officeart', anchor: anchor.id });
      return;
    }
    const plan = drawing.attributes.binaryDiagram as DocDiagram | undefined;
    const sign = plan && !connectors.length && drawingSign(plan);
    if (plan && sign && !drawing.attributes.excludedFromDefault) {
      drawing.attributes.disposition = 'represented';
      this.body.reading(drawing, 'text', sign, false, { backend: 'officeart', strokes: plan.items.map(i => i.id) });
      return;
    }
    this.body.issue('DRAWING_CONTENT_UNSUPPORTED', drawing.attributes.binaryDiagram
      ? 'Drawing schematic uses source positions with simplified styling.'
      : 'Drawing geometry is represented by its source shapes.', drawing);
  }

  private attachDiagram(drawing: WordObject, shapes: Shape[], layer: number, children: WordObject[], plan: ReturnType<typeof docDiagram>) {
    // Full paragraphs have line breaks and leading that affect where a
    // callout points. Only place short captions, never a reflowed story.
    if (!plan || shapes.some(s => s.textBox && !s.picture &&
        (this.stories.textboxes.get(layer + ':' + s.id)?.rootIds.length ?? Infinity) > 4)) return;
    drawing.attributes.binaryDiagram = plan;
    const frames = new Set(plan.items.map(item => item.picture).filter(Boolean));
    for (const child of children) if (frames.has(child.route)) child.attributes.diagramOwner = drawing.sourceId;
  }

  // A picture in a shape's textbox can be the exact BLIP used to paint
  // that shape. Keep both locators, but project the shared pixels only once.
  reconcile() {
    for (const { drawing, shapes, anchor, children, plan } of this.diagrams) {
      this.attachDiagram(drawing, shapes, anchor.layer, children, plan);
      this.describe(drawing, shapes, anchor.layer, anchor);
    }
    if (this.picture) {
      const anchors = [...this.anchors.entries()].filter(([, a]) => !a.layer)
        .map(([cp, a]) => ({ cp, id: a.id, bounds: a.bounds, positioning: a.positioning }));
      this.picture.locator.anchors = anchors;
      if (this.pictureAnchors.size === 1 && this.pictureShapes.length <= MAX_DIAGRAM_SHAPES) {
        const ordered = [...this.pictureShapes].sort((a, b) => a.offset - b.offset);
        this.attachDiagram(this.picture, ordered, 0, this.pictureChildren, pictureDiagram(anchors, ordered));
      }
      const anchor = anchors.length === 1 && anchors[0]?.id === this.pictureShapes[0]?.id ? anchors[0] : undefined;
      this.describe(this.picture, this.pictureShapes, 0, anchor && { ...anchor, layer: 0 });
    }
    if (!this.previews.size) return;
    const { stories, objects } = this.body.graph;
    const byStory = new Map(stories.map(s => [s.id, s]));
    const byId = new Map(objects.map(o => [o.sourceId, o]));
    const math = new Map(this.body.graph.representations.flatMap(r => r.kind === 'latex' && r.role === 'reading'
      && r.sourceCoverage === 'accounted' && r.admission === 'accepted' && r.text ? [[r.sourceId, r.text] as const] : []));
    const same = (a: WordObject, b: WordObject) => {
      const left = a.attributes.image as Record<string, unknown> | undefined;
      const right = b.attributes.image as Record<string, unknown> | undefined;
      return left?.sourceSha256 && left.sourceSha256 === right?.sourceSha256
        && JSON.stringify(left.crop) === JSON.stringify(right.crop) && left.width === right.width && left.height === right.height;
    };
    for (const [textbox, image] of this.previews) {
      const story = byStory.get(String(textbox.attributes.storyRef));
      if (!story || image.attributes.excludedFromDefault || story.attributes?.excludedFromDefault) continue;
      const content = story.rootIds.flatMap(id => {
        const root = byId.get(id)!;
        return root.kind === 'paragraph' ? root.childIds.map(k => byId.get(k)!) : [root];
      }).filter(item => !item.attributes.excludedFromDefault &&
        (item.kind !== 'text' || String(item.attributes.text).trim()));
      if (content.length !== 1) continue;
      const other = content[0]!;
      const formula = math.get(image.sourceId);
      const sameMath = !!formula && formula === math.get(other.sourceId);
      if (!sameMath && (other.kind !== 'picture' || !same(image, other))) continue;
      if (sameMath || other.attributes.pictureText && image.attributes.pictureText) image.attributes.duplicatePreviewOf = textbox.sourceId;
      else textbox.attributes.duplicatePreviewOf = image.sourceId;
      image.locator.textboxContent = other.locator;
    }
  }
}
