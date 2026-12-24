import type { DocumentConfig } from '../service-types.js';
import { emfEquationReading } from '../office/office-emf-equation.js';
import { wmfEquationReading, wmfMathType } from '../office/office-wmf-reading.js';
import { isInlineTimingSignificant, timingMarker } from './pptx-timing-reading.js';
import { timingSubjects } from './pptx-timing-subjects.js';
import { nameGraphFigures } from './pptx-graph-figures.js';
import { slideConnections } from '../office/shape-reading.js';
import { binaryCrop } from '../office/binary-art.js';
import type { OriginalPptOlePlacement } from './legacy-ppt-ole.js';
import { pptSourceRange } from './legacy-ppt-text.js';
import type { BinaryDirectory } from './ppt-binary-directory.js';
import { placeOutlines } from './pptx-outlines.js';
import { binaryConnections, binaryOutline, binaryShapes, binaryTables } from './ppt-binary-shapes.js';
import { shapeNumbering } from './ppt-binary-numbering.js';
import { binaryParagraphs } from './ppt-binary-text.js';
import { pictureCaption, previewName } from '../office/object-caption.js';
import { drawingLabels, labelSource } from '../office/office-preview-labels.js';
import { standaloneFormula } from '../office/formula-reading.js';
import { mediaMarker } from '../office/object-caption.js';
import { binaryTiming } from './ppt-binary-timing.js';
import { originalPptOleMathText } from './pptx-ppt-source-ole.js';
import { PptxOleMath } from './pptx-ole-math.js';
import type { PptxOleDocuments } from './pptx-ole-documents.js';
import type { PptxPictures } from './pptx-pictures.js';
import { orderSlideBlocks, positionMath, type PositionedReading } from './pptx-positioned-math.js';
import { pptxProvenance, type PptxBox, type PptxItem, type PptxPage,
  type PptxPicture, type PptxStructure, type PptxText } from './pptx-types.js';

interface Block extends PositionedReading { box: PptxBox | null; items: PptxItem[] }

export class BinarySlideReader {
  readonly warnings = new Set<string>();
  readonly audit: Record<string, unknown>[] = [];
  private texts = 0;
  private pictures = 0;
  private tables = 0;
  private readonly equations: PptxOleMath;
  private readonly ole = new Map<number, Map<number, OriginalPptOlePlacement>>();
  private readonly fonts;
  hasNotes = false;

  constructor(readonly directory: BinaryDirectory, readonly assets: PptxPictures, readonly embedded: PptxOleDocuments,
    private readonly config: DocumentConfig) {
    this.equations = new PptxOleMath(undefined, config);
    this.fonts = new Map(directory.text.fonts.map(font => [font.index, font]));
    for (const entry of directory.ole.placements) {
      let group = this.ole.get(entry.slide.order);
      if (!group) this.ole.set(entry.slide.order, group = new Map());
      group.set(entry.shapeId, entry);
    }
  }

  private async object(entry: OriginalPptOlePlacement, page: number, previewPart?: string) {
    const { data, program, sourceId, ...source } = entry;
    const audit: Record<string, unknown> = { program, sourceId, ...source };
    this.audit.push(audit);
    if (!data) return;
    const relatedPart = 'PowerPoint Document#storage-' + (entry.storage?.offset ?? entry.persistId);
    const math = await this.equations.readPayload({ program, data, relatedPart, evidence: { sourceId } });
    if (math?.equation) {
      const { text, verifiedEquation } = originalPptOleMathText(math);
      audit.status = math.status;
      audit.evidence = math.evidence;
      if (!text && previewPart) {
        const bytes = this.directory.figures.smallMetafile(previewPart);
        const formula = bytes && wmfMathType(bytes);
        if (formula) {
          audit.preview = { ...formula, part: previewPart };
          return { text: '$' + formula.text + '$', equation: true, preview: true, method: 'saved-wmf-mtef' };
        }
        const emf = bytes && emfEquationReading(bytes);
        const reading = emf ?? (bytes && wmfEquationReading(bytes, true));
        if (reading) {
          audit.preview = { ...reading, part: previewPart };
          if (reading.text) return { text: reading.text, equation: true, preview: true,
            method: emf ? 'saved-emf-text' : reading.layout ? 'saved-wmf-equation-layout' : 'saved-wmf-text' };
          const decoder = math.evidence.decoder as { provenance?: { mathematicalContent?: string } } | undefined;
          if (reading.blank && decoder?.provenance?.mathematicalContent === 'empty-source') {
            audit.status = 'empty';
            return { text: '', equation: true, empty: true };
          }
        }
      }
      if (!text || !verifiedEquation) this.warnings.add((text ? 'MATH_OBJECT_PARTIAL' : 'MATH_OBJECT_NOT_DECODED')
        + ': slide ' + page + ' ' + sourceId + ' contains unresolved source equation data.');
      return { text: text ? '$' + text + '$' : '', partial: !verifiedEquation, equation: true };
    }
    const child = await this.embedded.readOriginal({
      data, program, sourceId, relatedPart, relationshipId: 'object-' + entry.id,
    }, page, sourceId, this.warnings, !!previewPart && !!previewName(program));
    if (child?.document) return { text: '[embedded ' + child.document.format.toUpperCase() + ' document]', embedded: true };
    if (child?.unsupportedChart) return { text: '[chart · '
      + [child.chartTitle, ...child.seriesLabels ?? [], 'data unavailable'].filter(Boolean).join(' · ') + ']', partial: true };
  }

  async read(number: number) {
    const { directory } = this;
    const { identity, body, record, speaker, master, notesUnverified } = directory.page(number);
    const part = 'PowerPoint Document#slide-' + identity.slideId;
    const page: PptxPage = { page_no: number, sourceSlide: number, sourcePart: part, size: directory.size,
      ...(identity.hidden && { hidden: true }) };
    const { shapes, rules } = binaryShapes(directory, record, page);
    const structure: PptxStructure = { pages: { [number]: page }, texts: [], tables: [], pictures: [] };
    const blocks: Block[] = [], titles: PptxItem[] = [], labels = new Map<number, string>();
    const itemsByShape = new Map<number, PptxText[]>();
    const addText = (value: Omit<PptxText, 'self_ref'>) => {
      const text: PptxText = { ...value, self_ref: '#/texts/' + this.texts++ };
      structure.texts.push(text);
      return text;
    };
    const hidden = new Set(shapes.filter(s => s.hidden).map(s => s.id));
    const byId = new Map(shapes.map(s => [s.id, s]));
    for (const entry of body?.bodies ?? []) {
      const id = entry.shape?.id;
      const shape = id && byId.get(id);
      const box = shape && shape.box || null;
      const numbers = shape ? shapeNumbering(directory, shape.record, entry.runs) : undefined;
      const rows = binaryParagraphs(entry, this.fonts, master, numbers);
      const items = rows.map(({ range, raw, unresolved, numbering, ...row }) => {
        const item = addText({ ...row, sourceObject: shape ? shape.source : part + '/text-' + range.offset,
          content_layer: id && hidden.has(id) ? 'hidden' : 'body',
          ...(id && hidden.has(id) && { hiddenReason: 'shape-hidden' as const }),
          prov: [{ ...pptxProvenance(number, box), storage: entry.storage, range, raw, style: entry.style, numbering }],
          ...(unresolved && { visualDetail: true as const }) });
        if (unresolved) this.warnings.add('PPT_SYMBOL_UNRESOLVED: slide ' + number + ' contains unverified source symbols.');
        return item;
      });
      if (id) {
        labels.set(id, rows.map(row => row.text).join('\n'));
        itemsByShape.set(id, items);
      } else if (items[0]?.label === 'title') titles.push(...items);
      else if (items.length) blocks.push({ box, items });
    }
    const tableShapes = new Set<number>();
    for (const { table, cells, box } of binaryTables(shapes, labels, number)) {
      table.self_ref = '#/tables/' + this.tables++;
      table.sourceOrdinal = structure.tables.length + 1;
      structure.tables.push(table);
      blocks.push({ box, items: [table] });
      for (const cell of cells) tableShapes.add(cell.id);
    }
    const media = directory.media.slide(page, directory.children);
    const objects = this.ole.get(number);
    const uncovered: number[] = [];
    for (const shape of shapes) {
      const { id, box, props, source, picture } = shape;
      if (tableShapes.has(id) || shape.flags & 1) continue;
      const items: PptxItem[] = [...itemsByShape.get(id) ?? []];
      const clip = media.shape(shape.record, shape.hidden);
      const placement = !clip ? objects?.get(id) : undefined;
      const crop = binaryCrop(props);
      const sourceImage = picture && crop !== null ? directory.figures.part(picture) : undefined;
      const object = placement && await this.object(placement, number, !crop ? sourceImage : undefined);
      const layer = shape.hidden ? 'hidden' : 'body';
      const prov = [{ ...pptxProvenance(number, box), record: pptSourceRange(shape.record) }];
      let previewPicture: string | undefined;
      if (clip) {
        const caption = pictureCaption({ description: props.strings.get(0x381), shapeName: props.strings.get(0x380) });
        const marker = caption ? { ...clip, caption } : clip;
        items.push(addText({ text: mediaMarker(marker, this.config.readMaxLineLength), media: marker, label: 'object_marker',
          generated: true, content_layer: layer, sourceObject: source, prov }));
      } else if (picture && (!object?.equation || object.partial || object.preview)) {
        const preview: PptxPicture = { self_ref: '#/pictures/' + this.pictures++, label: 'picture', content_layer: layer,
          sourceObject: source, prov, sourceOrdinal: structure.pictures.length + 1, description: props.strings.get(0x381),
          ...(!object && placement && sourceImage && { previewName: previewName(placement.program) }),
          shapeName: props.strings.get(0x380), ...(object?.equation && { equationPreview: object.preview ? 'text' as const : 'partial' as const }) };
        if (sourceImage && !crop && !shape.hidden && !props.values.get(4) && !(shape.flags & 0xc0)
          && preview.previewName && labelSource(preview.previewName)) {
          const bytes = directory.figures.smallMetafile(sourceImage);
          const labels = bytes && drawingLabels(bytes);
          if (labels) preview.previewLabels = { part: sourceImage, ...labels };
        }
        structure.pictures.push(preview);
        this.assets.addBinary(part, preview, sourceImage, crop ?? undefined);
        if (object?.preview) previewPicture = preview.self_ref;
        else items.push(preview);
      }
      const projected = object?.text && object.equation && !object.partial && standaloneFormula(object.text);
      if (projected && !shape.hidden && !labels.has(id)) labels.set(id, projected);
      if (object?.text && placement) items.push(addText({ text: object.text, label: object.equation ? 'paragraph' : 'object_marker',
        ...(projected && projected !== object.text && { readingText: projected }),
        generated: !object.equation, content_layer: layer, sourceObject: placement.sourceId, placedShape: source,
        prov: previewPicture ? [{ ...prov[0]!, previewPicture, method: object.method }] : prov,
        ...(previewPicture && { previewText: true as const }),
        ...(object.partial && { visualDetail: true as const }) }));
      else if (placement && !picture) items.push(addText({ text: '[embedded object · unreadable]', label: 'object_marker',
        generated: true, content_layer: layer, sourceObject: source, prov, visualDetail: true }));
      if (picture && !clip && items.length) binaryOutline(page, shape);
      if (items[0]?.label === 'title' && !shape.hidden) titles.push(...items);
      else if (items.length) {
        const block: Block = { box, items };
        if (box && !shape.hidden && !props.values.get(4) && !(shape.flags & 0xc0)
            && items.every((row): row is PptxText => (row.label === 'paragraph' || items.length > 1 && row.label === 'list_item')
              && !row.text.includes('\n') && !row.visualDetail)) {
          block.binaryBox = box;
          if (object?.equation && !object.partial && items.length === 1) block.formula = items[0]!;
          else if (!object && items.length === 1 && /\S {2,}\S/u.test(items[0]!.text)) block.text = items[0]!;
          else if (!object && items.length > 1 && items.some(row => /\S\t* {3,}\S/u.test(row.text))) block.paragraphs = items;
          else if (!object && items.length === 1 && /^[\p{L}_][\p{L}\p{N}_]{0,19}$/u.test(items[0]!.text)) block.identifier = items[0]!;
        }
        blocks.push(block);
      }
      else if (!object?.empty && !shape.hidden && box && !(shape.flags & 0x500)
          && !(shape.type === 202 && itemsByShape.has(id))) {
        uncovered.push(id);
        binaryOutline(page, shape);
      }
    }
    const items: PptxItem[] = [...titles];
    const positioned = positionMath(blocks);
    for (const block of orderSlideBlocks(positioned)) items.push(...block.items);
    const marker = (text: string, suffix: string, facts: Pick<PptxText, 'diagram' | 'diagramMembers' | 'slideDetail' | 'visualDetail'> = {}) =>
      items.push(addText({ text, label: 'object_marker', generated: true, content_layer: 'body',
        sourceObject: part + '/' + suffix, prov: [pptxProvenance(number)], ...facts }));
    const graph = binaryConnections(shapes, rules, labels);
    if (graph) page.shapeGraph = graph;
    placeOutlines(page, structure);
    if (graph) {
      nameGraphFigures(graph, structure);
      for (const [index, { text, diagram, diagramMembers, slideDetail }] of slideConnections(graph, number, this.config.readMaxLineLength).entries()) {
        marker(text, 'connections:' + index, { diagram: diagram ?? 'connection-note', diagramMembers, slideDetail });
      }
    }
    const located = new Set(page.outlines?.filter(o => o.over || o.around).map(o => o.id));
    const remaining = uncovered.filter(id => !located.has(id)).length;
    if (remaining >= 2) marker(`[${remaining} drawings]`, 'drawings', { visualDetail: true });
    const timing = binaryTiming(directory.stream, record, directory.children, new Set(byId.keys()), this.config.maxNestingDepth, media.effect);
    for (const [i, sound] of media.additional(record).entries()) {
      items.push(addText({ text: mediaMarker(sound), media: sound, label: 'object_marker', generated: true,
        content_layer: 'body', sourceObject: part + '/sound-' + (i + 1), prov: [pptxProvenance(number)] }));
    }
    if (timing) {
      page.timing = timing;
      timingSubjects(timing, page, structure, undefined, this.config.readMaxLineLength);
      if (isInlineTimingSignificant(timing)) {
        marker(timingMarker(timing, number, this.config.readMaxLineLength), 'timing', { slideDetail: { field: 'timing' } });
      }
    }
    if (notesUnverified) marker('[speaker notes · source mapping unverified]', 'notes');
    for (const entry of speaker?.bodies ?? []) {
      const rows = binaryParagraphs(entry, this.fonts);
      if (!rows.length) continue;
      items.push(addText({ text: rows.map(r => r.text).join('\n'), label: 'paragraph', content_layer: 'notes',
        sourceObject: part + '/notes-' + entry.record.offset, prov: [{ page_no: number, record: entry.record, storage: entry.storage }] }));
      this.hasNotes = true;
    }
    return { page, structure, items };
  }
}
