import { mediaMarker, pictureCaption, previewName } from '../office/object-caption.js';
import { standaloneFormula } from '../office/formula-reading.js';
import { MATH_GAP_LABEL } from '../office/office-math-gaps.js';
import { slideInventory } from '../office/object-coverage.js';
import { isInlineTimingSignificant, timingMarker } from './pptx-timing-reading.js';
import { diagramSubjects, timingSubjects, type DiagramSubjects } from './pptx-timing-subjects.js';
import { slideTiming } from './pptx-timing.js';
import { diagramReading } from '../office/diagram-reading.js';
import { diagramColors } from './pptx-diagram-colors.js';
import { nameGraphFigures } from './pptx-graph-figures.js';
import { slideConnections } from '../office/shape-reading.js';
import { mediaPath, type MediaPart } from '../image/media-containers.js';
import { officeMedia } from '../office/ooxml-media.js';
import { DEFAULT_CONFIG } from '../config.js';
import { resolveEmbeddedChartWorkbookFormula } from '../office/ooxml-chart-fallback.js';
import { collectOoxmlChartFormulas, ooxmlChartTitle } from '../office/ooxml-charts.js';
import { diagramCompanion, enrichOoxmlDiagramWithDrawing, ooxmlDiagramOutline, ooxmlDiagramRelationship, type OoxmlDiagramOptions, type OoxmlDiagramOutline } from '../office/ooxml-diagrams.js';
import type { DocumentConfig } from '../service-types.js';
import { chartSummary, chartTable, chartTitle } from './pptx-charts.js';
import { pptxMathFallbackText, pptxMathLatex, renderPptxOmml } from './pptx-compat-math.js';
import { sourceXmlPath } from './pptx-compat-tree.js';
import { projectSymbols } from './pptx-compat-symbols.js';
import { isObjectMarker, PptxCompatibility } from './pptx-compat.js';
import { DocumentError } from '../errors.js';
import type { OriginalPptOleName } from './legacy-ppt-ole.js';
import { PptxEmbeddedWords } from './pptx-embedded-word.js';
import { bindPictureGaps } from './pptx-picture-gaps.js';
import { placeOutlines } from './pptx-outlines.js';
import { inspectSlideLayout } from './pptx-layout.js';
import { coveredByOpaqueRects, intersectsBox, isOpaqueCover, isPlainPicturePlacement, shapeTree, union } from './pptx-geometry.js';
import type { PptxEmbeddedDocumentReading, PptxOleDocuments } from './pptx-ole-documents.js';
import { isEquationProgram, type PptxOleMath } from './pptx-ole-math.js';
import { hiddenSlide, PptxPackage, pptxRelationshipKind } from './pptx-package.js';
import { paragraphSections, type ParagraphFallback } from './pptx-paragraph-order.js';
import { pictureLatex } from './pptx-latex-pictures.js';
import { slideInk } from './pptx-ink.js';
import { PptxPictures } from './pptx-pictures.js';
import { orderSlideBlocks, positionMath, type PositionedReading } from './pptx-positioned-math.js';
import { leafPptxShapes, originalPptOleEvidence, originalPptOleMathText, positionOriginalPptOle, similarPptxObjectBounds,
  standalonePptxEquation } from './pptx-ppt-source-ole.js';
import { matchOriginalPptSlide, matchOriginalPptText, MIN_PPT_SLIDE_PAIRING_TEXT, type OriginalPptSlide } from './pptx-ppt-source-text.js';
import { placeholderOf, placeholderType, shapeNonvisual, shapeTreeElement } from './pptx-placeholders.js';
import { detectShapeGrid } from './pptx-shape-grid.js';
import { PptxStyleParts } from './pptx-style-parts.js';
import { PptxSymbolAudit } from './pptx-symbol-audit.js';
import { tableFallbackImage } from './pptx-table-fallback.js';
import { hasTableImageGrid, type TableFill } from './pptx-table-images.js';
import { nativeTable, tableCell, tableRecord } from './pptx-tables.js';
import { extractShapeHyperlink, furnitureEvidence, isTitle, paragraphFormulaColumn, paragraphText, shapeParagraphs, type HyperlinkResolver } from './pptx-text.js';
import type { DrawingFontTheme, DrawingTextStyles } from './pptx-text-styles.js';

const diagramRelationship = (frame: XmlNode): string | undefined => ooxmlDiagramRelationship(frame);
const diagramOutline = (root: XmlNode, options?: OoxmlDiagramOptions): OoxmlDiagramOutline =>
  ooxmlDiagramOutline(root, paragraph => paragraphText(paragraph), options);
import { pptxProvenance } from './pptx-types.js';
import type { PptxBox, PptxItem, PptxPage, PptxPicture, PptxShapeNode, PptxStructure, PptxTable, PptxText } from './pptx-types.js';
import { A, C, CX, DGM, DSP, P, P14, R, child, children, descendants, get, isXml, qattr, xmlInteger } from './pptx-xml.js';
import { inlinePptxXmlFragment, type PptxXmlFragment } from './pptx-xml-fragments.js';
import type { XmlNode } from '../word/word-xml.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';

const MAX_MARKER_TITLE_CHARS = 120;
const MAX_PARAGRAPH_PREVIEWS_PER_SLIDE = 8;
const OPTIONAL_COMMENT_NAMES = new Set(['cm', 'comment', 'reply']);
const AUTHOR_NAMES = new Set(['cmAuthor', 'author']);
type Grid = NonNullable<ReturnType<typeof detectShapeGrid>>;

type TextFacts = Partial<Pick<PptxText, 'marker' | 'depth' | 'furniture' | 'author' | 'created' | 'generated' | 'diagram' | 'diagramMembers' | 'slideDetail' | 'visualDetail' | 'xmlFragment' | 'formulaColumnRows' | 'media' | 'alignedColumns' | 'accentColors' | 'highlights'>>;

interface Block extends PositionedReading {
  box: PptxBox | null;
  items?: PptxItem[];
  children?: Block[];
  title?: boolean;
  paragraphPreview?: { fallback: ParagraphFallback; items: PptxText[] };
}
interface ParagraphSplit { sections: Block[]; saveEvidence: () => void }
interface Slide {
  page: number;
  slideNumber: number;
  part: string;
  relationships: ReadonlyMap<string, XlsxRelationship>;
  embeddedWords: ReadonlyMap<XmlNode, string>;
  styles: DrawingTextStyles;
  bullets: PptxSymbolAudit;
  theme?: DrawingFontTheme;
  furniture: PptxText[];
  equationPreviews: Map<PptxText, string>;
  paragraphPreviews: number;
  links: Map<XmlNode, string>;
  structure: PptxStructure;
  diagramSubjects?: Map<number, DiagramSubjects>;
  sourcePictures?: Map<PptxShapeNode, PptxPicture>;
  media: ReadonlyMap<string, { item: MediaPart; ordinal: number }>;
}

function localChild(node: XmlNode, name: string): XmlNode | undefined {
  return node.children.find(item => item.local === name);
}

function firstRelationship(relationships: ReadonlyMap<string, XlsxRelationship>, kind: string): XlsxRelationship | undefined {
  for (const relation of relationships.values()) if (!relation.external && pptxRelationshipKind(relation) === kind) return relation;
}

// DrawingML run sizes are hundredths of a point. Only compare horizontal
// single-paragraph boxes when the source gives a consistent text size.
function paragraphEmu(paragraph: XmlNode): number | undefined {
  const fallback = child(child(paragraph, A, 'pPr'), A, 'defRPr');
  let size: number | undefined;
  for (const run of children(paragraph, A, 'r')) {
    if (!child(run, A, 't')?.text.trim()) continue;
    const value = xmlInteger(get(child(run, A, 'rPr'), 'sz') ?? get(fallback, 'sz'));
    if (!value || value < 100 || value > 400_000 || (size && size !== value)) return;
    size = value;
  }
  return size && size * 127;
}

function shapeLocator(slide: Slide, node: PptxShapeNode): string { return `${slide.part}#shape-${node.shapeId}`; }

function compactChartTitle(root: XmlNode, resolveFormula?: import('../office/ooxml-charts.js').OoxmlChartFormulaResolver): string {
  let title = '', scalars = 0;
  const raw = resolveFormula ? ooxmlChartTitle(root, paragraph => paragraphText(paragraph), resolveFormula) : chartTitle(root);
  for (const scalar of raw.replace(/\s+/gu, ' ')) {
    title += scalar;
    if (++scalars === MAX_MARKER_TITLE_CHARS) break;
  }
  return title.trimEnd();
}

function cleanLinkTarget(raw: string): string {
  return raw.replace(/[\u0000-\u001f\u007f]+/gu, ' ').trim().slice(0, 240);
}

function basenameOfTarget(target: string): string {
  const clean = target.replace(/\\/g, '/').split('?')[0]?.split('#')[0] ?? target;
  return clean.split('/').at(-1)?.trim() || clean;
}

export class PptxSlideReader {
  readonly originalOleAudit: Record<string, unknown>[] = [];
  readonly compatibility = new PptxCompatibility();
  readonly warnings = new Set<string>();
  readonly layers = new Set<PptxText['content_layer']>();
  shapeGrids = 0;
  private textCount = 0;
  private tableCount = 0;
  private pictureCount = 0;
  private authors?: Map<string, string>;
  private readonly styleParts: PptxStyleParts;
  private readonly checkedMedia = new Map<string, MediaPart>();
  private readonly originalNameHints = new WeakMap<XmlNode, OriginalPptOleName>();

  constructor(private readonly pkg: PptxPackage, private readonly pictures: PptxPictures,
    private readonly embeddedWords: PptxEmbeddedWords, private readonly embeddedMath: PptxOleMath,
    private readonly embeddedDocuments: PptxOleDocuments, private readonly normalized: boolean,
    private readonly config: DocumentConfig = DEFAULT_CONFIG) {
    this.styleParts = new PptxStyleParts(pkg, (page, kind, part) => this.optionalUnavailable(page, kind, part), normalized);
  }

  private text(slide: Slide, label: PptxText['label'], text: string, box: PptxBox | null, sourceObject: string,
    layer: PptxText['content_layer'] = 'body', facts: TextFacts = {}): PptxText {
    const item: PptxText = { self_ref: `#/texts/${this.textCount++}`, label, content_layer: layer, text,
      prov: [pptxProvenance(slide.page, box)], sourceObject, ...facts };
    slide.structure.texts.push(item);
    this.layers.add(layer);
    return item;
  }

  private table(slide: Slide, item: PptxTable): PptxTable {
    item.self_ref = `#/tables/${this.tableCount++}`;
    item.sourceOrdinal = slide.structure.tables.length + 1;
    slide.structure.tables.push(item);
    return item;
  }

  private marker(slide: Slide, node: PptxShapeNode, kind: string, text: string, visualDetail = true): PptxText {
    return { self_ref: `slide:${slide.page}:shape:${node.shapeId}:${kind}`, label: 'object_marker',
      content_layer: 'body', text, prov: [pptxProvenance(slide.page, node.box)], generated: true, ...(visualDetail && { visualDetail: true }) };
  }

  private optionalUnavailable(page: number, kind: string, part: string): void {
    this.warnings.add(`PPTX_PART_UNAVAILABLE: slide ${page} could not read ${kind} part ${part}.`);
  }

  private async optionalXml(page: number, relation: XlsxRelationship, kind: string, rootName?: string,
    rootNamespace = P): Promise<XmlNode | undefined> {
    const part = this.pkg.target(relation);
    if (!part) {
      this.optionalUnavailable(page, kind, relation.target);
      return;
    }
    try { return await this.pkg.xml(part, rootName, rootNamespace); }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
      this.optionalUnavailable(page, kind, part);
    }
  }

  private async relatedSymbols(slide: Slide, root: XmlNode, part: string): Promise<void> {
    const styles = await this.styleParts.related(slide.page, part, slide.theme);
    projectSymbols(root, part, this.compatibility.audit, slide.page, styles);
  }

  private splitParagraphs(slide: Slide, block: Block, siblings: readonly Block[]): ParagraphSplit | undefined {
    const { paragraphPreview, box } = block;
    if (!paragraphPreview || !box || slide.paragraphPreviews >= MAX_PARAGRAPH_PREVIEWS_PER_SLIDE) return;
    const peers = siblings.flatMap(({ box: peer }) => peer && peer[1] > box[1] && peer[3] < box[3]
      && peer[1] < peer[3] && peer[0] < peer[2]
      && Math.min(peer[2], box[2]) - Math.max(peer[0], box[0]) >= (peer[2] - peer[0]) / 2 ? [peer] : []);
    if (!peers.length) return;
    const { fallback, items } = paragraphPreview;
    slide.paragraphPreviews++;
    const raster = this.pictures.paragraphRows(fallback.relationshipId, slide.relationships);
    const layout = raster && paragraphSections(box, items.length, raster, peers, fallback.fillRect);
    if (!layout || !raster) return;
    const { part, sha256, width, height } = raster;
    return {
      sections: layout.sections.map(section => ({ box: section.box, items: items.slice(section.start, section.end) })),
      saveEvidence: () => {
        for (const [index, item] of items.entries()) {
          item.prov[0]!.readingPosition = { method: 'alternate-content-preview', ...fallback, part, sha256, width, height, rows: layout.bands[index] };
        }
      },
    };
  }

  private appendOrdered(slide: Slide, blocks: Block[], items: PptxItem[], top = false): void {
    const placed: Block[] = [];
    for (const block of top ? blocks : positionMath(blocks)) {
      if (top && block.title) {
        for (const item of block.items ?? []) items.push(item);
      } else placed.push(block);
    }
    const splits: ParagraphSplit[] = [];
    const sections = placed.flatMap(block => {
      const split = this.splitParagraphs(slide, block, placed);
      if (!split) return [block];
      splits.push(split);
      return split.sections;
    });
    let ordered = orderSlideBlocks(sections);
    if (splits.length) {
      const positions = new Map(ordered.map((block, index) => [block, index]));
      if (splits.some(split => split.sections.some((section, index) => index > 0
        && positions.get(section)! < positions.get(split.sections[index - 1]!)!))) ordered = orderSlideBlocks(placed);
      else for (const split of splits) split.saveEvidence();
    }
    for (const block of ordered) {
      if (block.children) this.appendOrdered(slide, block.children, items);
      else for (const item of block.items ?? []) items.push(item);
    }
  }

  private hyperlinkResolver(slide: Slide): HyperlinkResolver {
    return (hlink: XmlNode) => {
      const link = (target: string, external = false) => {
        slide.links.set(hlink, target);
        return external ? '[link ' + JSON.stringify(target) + ']' : '[link -> ' + target + ']';
      };
      const action = get(hlink, 'action')?.trim() ?? '';
      const relId = qattr(hlink, R, 'id');
      const rel = relId ? slide.relationships.get(relId) : undefined;
      if (action.toLowerCase().startsWith('ppaction://hlinksldjump')) {
        const part = this.pkg.target(rel);
        const targetSlide = part ? this.pkg.directory.slideIndexByPart.get(part.toLowerCase()) : undefined;
        return targetSlide !== undefined ? link('slide ' + targetSlide) : undefined;
      }
      const showJump = /^ppaction:\/\/hlinkshowjump\?jump=(nextslide|previousslide|firstslide|lastslide)$/iu.exec(action);
      if (showJump) return link(showJump[1]!.toLowerCase().replace(/slide$/u, ' slide'));
      if (rel?.external && rel.target) {
        const target = cleanLinkTarget(rel.target);
        if (target) return link(target, true);
      }
      if (!rel?.external && rel?.part) {
        const part = this.pkg.target(rel);
        const targetSlide = part ? this.pkg.directory.slideIndexByPart.get(part.toLowerCase()) : undefined;
        if (targetSlide !== undefined) return link('slide ' + targetSlide);
      }
      return undefined;
    };
  }

  private detectMedia(slide: Slide, element: XmlNode): PptxText['media'] | undefined {
    const nvPr = child(shapeNonvisual(element), P, 'nvPr');
    if (!nvPr) return undefined;
    const videoNode = child(nvPr, A, 'videoFile') ?? child(nvPr, A, 'quickTimeFile');
    const audioNode = child(nvPr, A, 'audioFile') ?? child(nvPr, A, 'wavAudioFile');
    let p14Media: XmlNode | undefined;
    for (const node of descendants(nvPr)) {
      if (node.local === 'media' && (node.ns === P14 || node.ns.includes('/powerpoint/'))) {
        p14Media = node;
        break;
      }
    }
    if (!videoNode && !audioNode && !p14Media) return undefined;
    const relId = qattr(p14Media, R, 'embed')
      ?? qattr(p14Media, R, 'link')
      ?? qattr(videoNode, R, 'link')
      ?? qattr(videoNode, R, 'embed')
      ?? qattr(audioNode, R, 'link')
      ?? qattr(audioNode, R, 'embed');
    const rel = relId ? slide.relationships.get(relId) : undefined;
    const kind: 'audio' | 'video' = videoNode ? 'video'
      : audioNode ? 'audio'
      : (rel?.type.toLowerCase().includes('audio') || /\.(?:mp3|wav|aif[fc]?|m4a|wma|ogg|aac|flac)$/iu.test(rel?.target ?? '')) ? 'audio' : 'video';
    const rawTarget = rel?.target?.trim();
    const target = rel?.part && !rel.external ? this.pkg.archive.physicalName(rel.part) : undefined;
    const bound = target ? slide.media.get(target) : undefined;
    const file = bound?.item;
    const name = rawTarget ? basenameOfTarget(rawTarget) : undefined;
    const property = child(shapeNonvisual(element), P, 'cNvPr');
    const caption = pictureCaption({ title: get(property, 'title'), description: get(property, 'descr'), name: get(property, 'name') });
    return {
      kind: file?.kind ?? kind,
      ...(caption && { caption }),
      ...(file && { sourcePart: file.part }),
      ...(bound && (bound.item.unavailable ? { unavailable: bound.item.unavailable }
        : { route: mediaPath(bound.item, bound.ordinal, slide.page) })),
      ...(name ? { name } : {}),
      ...(rel?.external ? { external: true } : {}),
      ...(rawTarget ? { target: cleanLinkTarget(rawTarget) } : {}),
    };
  }

  private async readChartEmbeddedWorkbook(chartPart: string): Promise<{ part: string; bytes: Buffer } | undefined> {
    let rels: Map<string, XlsxRelationship>;
    try {
      rels = await this.pkg.relations(chartPart);
    } catch {
      return undefined;
    }
    for (const rel of rels.values()) {
      if (rel.external) continue;
      const kind = pptxRelationshipKind(rel);
      const target = this.pkg.target(rel);
      if (!target) continue;
      if (kind === 'package' || kind === 'oleObject' || /\.xlsx?$/iu.test(target)) {
        const size = this.pkg.archive.size(target);
        const maxBytes = this.config.maxUncompressedBytes;
        if (size === undefined || size === 0 || size > maxBytes) return { part: target, bytes: Buffer.alloc(0) };
        return { part: target, bytes: this.pkg.archive.readSync(target, maxBytes) };
      }
    }
    return undefined;
  }

  private textBlock(slide: Slide, node: PptxShapeNode): Block | undefined {
    const resolveLink = this.hyperlinkResolver(slide);
    const paragraphs = shapeParagraphs(node.element, slide.styles, slide.slideNumber, resolveLink);
    const shapeLink = extractShapeHyperlink(node.element, resolveLink);
    const media = this.detectMedia(slide, node.element);
    if (!paragraphs.length && !media) return;
    if (paragraphs.length && isObjectMarker(node.element)) return { box: node.box, items: [this.marker(slide, node, 'embedded-object', paragraphs[0]!.text)] };
    const locator = shapeLocator(slide, node), title = isTitle(node.element);
    const items: PptxText[] = [], heading: typeof paragraphs = [];
    for (const paragraph of paragraphs) {
      const source = `${locator}/paragraph-${paragraph.number}`;
      if (paragraph.bulletSymbols) {
        const context = { format: 'pptx', part: slide.part, slide: slide.page, sourceId: source };
        slide.bullets.record('mappings', context, paragraph.bulletSymbols.filter(item => item.decoded !== undefined));
        slide.bullets.record('unmapped', context, paragraph.bulletSymbols.filter(item => item.decoded === undefined));
      }
      const evidence = furnitureEvidence(node.element, paragraph.element, slide.styles);
      const emphasis = { ...(paragraph.highlights && { highlights: paragraph.highlights }),
        ...(paragraph.accent && { accentColors: [paragraph.accent] }) };
      if (evidence) {
        const bareNumber = evidence.kind === 'placeholder' && evidence.role === 'slide-number'
          && !child(paragraph.element, A, 'fld') && /^(?:[+-]?\d+|<number>)$/u.test(paragraph.text.trim());
        const text = bareNumber ? String(slide.slideNumber) : paragraph.text;
        slide.furniture.push(this.text(slide, 'paragraph', text, node.box, source, 'furniture', {
          furniture: { ...evidence, contentLayer: 'furniture', sourceObject: source, slideNumber: slide.slideNumber },
        }));
      } else if (title && !paragraph.isList) heading.push(paragraph);
      else if (paragraph.isList) items.push(this.text(slide, 'list_item', paragraph.text, node.box, source, 'body',
        { marker: paragraph.marker, depth: paragraph.depth, ...emphasis }));
      else {
        const formulaColumnRows = node.gridTrusted ? paragraphFormulaColumn(paragraph.element) : undefined;
        const emuPerEm = node.gridTrusted && paragraphs.length === 1 && !paragraph.text.includes('\n')
          ? paragraphEmu(paragraph.element) : undefined;
        const prose = node.shapeId > 0 && !formulaColumnRows && !/^\s*\$.*\$\s*$/su.test(paragraph.text)
          ? { shape: node.shapeId, paragraph: paragraph.number, ...(emuPerEm && { emuPerEm }) } : undefined;
        items.push(this.text(slide, 'paragraph', paragraph.text, node.box, source, 'body', {
          ...emphasis,
          ...(formulaColumnRows && { formulaColumnRows }),
          ...(paragraph.alignedColumns ? { alignedColumns: paragraph.alignedColumns } : prose && { prose }),
        }));
      }
    }
    if (heading.length) items.unshift(this.text(slide, 'title', heading.map(value => value.text.trim()).join(' '), node.box,
      `${locator}/paragraph-${heading[0]!.number}`));
    if (shapeLink && items.length) {
      const last = items.at(-1)!;
      if (!last.text.includes(shapeLink)) last.text = `${last.text} ${shapeLink}`;
    }
    if (media) {
      const mediaLabel = mediaMarker(media, this.config.readMaxLineLength);
      items.push(this.text(slide, 'object_marker', mediaLabel, node.box, `${locator}/media`, 'body', { generated: true, media }));
    }
    if (!items.length) return;
    const separated = items.length > 1 && items.length === paragraphs.length && paragraphs.every((paragraph, index) =>
      !paragraph.text.includes('\n') && (!index || paragraph.number > paragraphs[index - 1]!.number + 1));
    const fallback = node.gridTrusted && !title && separated ? this.compatibility.paragraphFallback(node.element) : undefined;
    return { box: node.box, items, title, ...(fallback && { paragraphPreview: { fallback, items } }) };
  }

  private pictureBlock(slide: Slide, node: PptxShapeNode): Block {
    const properties = child(shapeNonvisual(node.element), P, 'cNvPr');
    const description = get(properties, 'descr'), title = get(properties, 'title');
    const shapeLink = extractShapeHyperlink(node.element, this.hyperlinkResolver(slide));
    const media = this.detectMedia(slide, node.element);
    const locator = shapeLocator(slide, node);
    const record: PptxPicture = { self_ref: `#/pictures/${this.pictureCount++}`, label: 'picture', content_layer: 'body',
      prov: [pptxProvenance(slide.page, node.box)], sourceObject: locator,
      sourceOrdinal: slide.structure.pictures.length + 1, ...(description && { description }), ...(title && { title }),
      ...(node.shapeName && { shapeName: node.shapeName }),
      ...(isPlainPicturePlacement(node) && { plainPlacement: true }) };
    const modelId = this.compatibility.modelPreview(node.element);
    const model = modelId && slide.relationships.get(modelId);
    if (model && !model.external && model.part && model.type === 'http://schemas.microsoft.com/office/2017/06/relationships/model3d'
        && this.pkg.archive.has(model.part)) record.modelPreview = model.part;
    this.pictures.add(node.element, slide.relationships, slide.part, record);
    slide.structure.pictures.push(record);
    if (!shapeLink && !media) slide.sourcePictures?.set(node, record);
    this.layers.add('body');
    const items: PptxItem[] = media ? [] : [record];
    if (media) {
      const mediaMeta = { ...media, previewPicture: record.self_ref };
      const mediaLabel = mediaMarker(media, this.config.readMaxLineLength);
      items.push(this.text(slide, 'object_marker', mediaLabel, node.box, `${locator}/media`, 'body', { generated: true, media: mediaMeta }));
    } else if (shapeLink) {
      items.push(this.text(slide, 'object_marker', shapeLink, node.box, `${locator}/link`, 'body', { generated: true }));
    }
    return { box: node.box, items };
  }

  private gridBlock(slide: Slide, node: PptxShapeNode, grid: Grid): Block {
    this.shapeGrids++;
    const cells = grid.cells.slice().sort((a, b) => a.row - b.row || a.column - b.column).map(cell =>
      tableCell(cell.row, cell.column, cell.text, cell.rowSpan, cell.colSpan, {
        sourceObject: `${slide.part}#shape-${cell.shapeId}`, associationConfidence: 'shape-grid',
      }));
    const table = tableRecord(slide.page, grid.box, grid.rows, grid.columns, cells, shapeLocator(slide, node) + '/shape-grid', {
      columnWidths: grid.columnEdges.slice(1).map((edge, index) => edge - grid.columnEdges[index]!),
      rowHeights: grid.rowEdges.slice(1).map((edge, index) => edge - grid.rowEdges[index]!),
      geometryTrusted: true, reconstruction: { method: 'shape-grid', cells: cells.length },
    });
    return { box: grid.box, items: [this.table(slide, table)] };
  }

  private async fragmentBlock(slide: Slide, node: PptxShapeNode, fragment: PptxXmlFragment,
    source: { part: string; relationshipId?: string; locator?: string; chartSheet?: string }, prior?: Block): Promise<Block> {
    const { kind, root, sha256, container } = fragment, path = sourceXmlPath(root);
    const { part, relationshipId, locator = shapeLocator(slide, node), chartSheet } = source;
    const xmlFragment = { part, nodePath: path, ...(relationshipId && { relationshipId }), ...(sha256 && { sha256 }),
      ...(container && { container }), ...(chartSheet && { chartSheet }) };
    const sourceObject = `${part}#${path.length ? 'node-' + path.join('.') : 'root'}`;
    const previews = prior?.items?.filter(item => item.label === 'picture') ?? [];
    const marker = (title: string, inspect = true) => this.text(slide, 'object_marker',
      '[' + title + ']',
      node.box, sourceObject, 'body', { generated: true, xmlFragment, ...(inspect && !previews.length && { visualDetail: true }) });
    if (kind === 'chart') {
      if (relationshipId && this.pkg.archive.size(part) !== undefined) await this.relatedSymbols(slide, root, part);
      else if (relationshipId) projectSymbols(root, part, this.compatibility.audit, slide.page, await this.styleParts.owned(part));
      const title = compactChartTitle(root);
      const extracted = chartTable(root, slide.page, node.box, locator + '/chart', {});
      const table = extracted?.table;
      const summary = chartSummary(extracted?.data);
      const label = `chart${title ? ': ' + title : ''}${summary ? '; ' + summary : ''}`;
      if (!table && chartSheet) this.warnings.add(`PPTX_EMBEDDED_DOCUMENT_UNAVAILABLE: slide ${slide.page} ${sourceObject} (chart cache has no readable values).`);
      else if (!table) this.optionalUnavailable(slide.page, 'chart cache', sourceObject);
      else Object.assign(table, { relatedPart: part, xmlFragment });
      return { box: node.box, items: [table ? this.table(slide, table) : marker(label), ...previews] };
    }
    if (kind === 'word-table') {
      const table = await this.embeddedWords.fragment(root, source, sha256, slide.page, node.box, locator, this.warnings);
      if (!table) return { box: node.box, items: [marker('embedded Word table'), ...previews] };
      table.xmlFragment = xmlFragment;
      return { box: node.box, items: [this.table(slide, table), ...(previews.length ? previews : [marker('embedded Word layout')])] };
    }
    const styles = relationshipId ? await this.styleParts.related(slide.page, part, slide.theme) : slide.styles;
    const conversion = renderPptxOmml(root, styles), latex = pptxMathLatex(conversion);
    this.compatibility.recordMathFragment(conversion, part, slide.page, sourceObject);
    const text = latex ? `$${latex}$` : pptxMathFallbackText(root);
    const reading = text.trim() ? this.text(slide, 'paragraph', text, node.box, sourceObject, 'body', { xmlFragment })
      : marker('equation unavailable');
    return { box: node.box, items: [reading, ...previews] };
  }

  private async embeddedDocumentBlock(slide: Slide, node: PptxShapeNode, reading: PptxEmbeddedDocumentReading, prior?: Block): Promise<Block | undefined> {
    const { document, charts, relatedPart } = reading;
    if (!document && !charts.length) return prior;
    const items: PptxItem[] = [];
    const locator = document?.sourceId ?? shapeLocator(slide, node);
    for (const [index, chart] of charts.entries()) {
      const chartBlock = await this.fragmentBlock(slide, node, chart.fragment, { part: `${relatedPart}!/${chart.part}`,
        chartSheet: chart.sheet, locator: `${locator}/workbook-charts/${index + 1}` });
      items.push(...chartBlock.items ?? []);
    }
    if (prior?.items?.some(item => item.label === 'picture' || item.label === 'table')) items.push(...prior.items);
    if (document) {
      const label = `[embedded ${document.format.toUpperCase()} document]`;
      items.push(this.text(slide, 'object_marker', label, node.box, document.sourceId, 'body', { generated: true }));
    }
    return { box: node.box, items };
  }

  private async frameBlock(slide: Slide, node: PptxShapeNode): Promise<Block> {
    const element = node.element, locator = shapeLocator(slide, node);
    const graphic = child(child(element, A, 'graphic'), A, 'graphicData');
    const fragment = inlinePptxXmlFragment(graphic);
    if (fragment) return this.fragmentBlock(slide, node, fragment, { part: slide.part });
    if (child(graphic, A, 'tbl')) {
      const source = locator + '/table';
      if (!node.gridTrusted) this.warnings.add(`TABLE_GEOMETRY_UNVERIFIED: slide ${slide.page} ${source} has no verified axis-aligned cell coordinates for positioned text association.`);
      const table = nativeTable(element, slide.page, node.box, source, node.gridTrusted, slide.relationships, slide.slideNumber);
      const preview = tableFallbackImage(table, this.compatibility.tableFallback(element), slide.relationships,
        (id, ratio) => this.pictures.tableAspectMatches(id, slide.relationships, ratio));
      if (preview) {
        const picture: PptxPicture = {
          self_ref: `#/pictures/${this.pictureCount++}`, label: 'picture', content_layer: 'body',
          prov: [pptxProvenance(slide.page, node.box)], sourceObject: source,
          sourceOrdinal: slide.structure.pictures.length + 1,
        };
        this.pictures.addRelationship(preview, slide.relationships, slide.part, picture, undefined, true);
        table.alternatePicture = picture.self_ref;
        slide.structure.pictures.push(picture);
      }
      if (hasTableImageGrid(table)) table.cellImageGrid = true;
      const cellPictures = new Map<string, string>();
      for (const cell of table.data.table_cells) {
        for (const image of cell.imageSources ?? []) {
          const relId = typeof image.relationshipId === 'string' ? image.relationshipId : undefined;
          const part = typeof image.part === 'string' ? image.part : undefined;
          if (!relId || !part || image.external === true) continue;
          const { crop, fillRect } = image as TableFill;
          const geometry = table.cellImageGrid || !crop && !fillRect ? undefined : { crop, fillRect };
          const key = JSON.stringify([part, geometry]);
          let pictureRef = cellPictures.get(key);
          if (!pictureRef) {
            const record: PptxPicture = {
              self_ref: `#/pictures/${this.pictureCount++}`,
              label: 'picture',
              content_layer: 'body',
              prov: [pptxProvenance(slide.page, node.box)],
              sourceObject: cell.sourceObject ?? source, sourceOrdinal: slide.structure.pictures.length + 1,
            };
            slide.structure.pictures.push(record);
            this.pictures.addRelationship(relId, slide.relationships, slide.part, record, geometry);
            pictureRef = record.self_ref!;
            cellPictures.set(key, pictureRef);
          }
          image.picture = pictureRef;
        }
      }
      return { box: node.box, items: [this.table(slide, table)] };
    }
    const chart = child(graphic, C, 'chart') ?? child(graphic, CX, 'chart');
    if (chart) {
      const reference = slide.relationships.get(qattr(chart, R, 'id') ?? '');
      const kind = reference && pptxRelationshipKind(reference);
      const relation = kind === 'chart' || kind === 'chartEx' ? reference : undefined;
      const root = relation && await this.optionalXml(slide.page, relation, 'chart', 'chartSpace', kind === 'chartEx' ? CX : C);
      const part = this.pkg.target(relation);
      if (root && part) await this.relatedSymbols(slide, root, part);
      if (!root && !relation) this.optionalUnavailable(slide.page, 'chart', locator);
      const fallback = root && part
        ? await resolveEmbeddedChartWorkbookFormula(root, part, p => this.readChartEmbeddedWorkbook(p), this.config)
        : {};
      const title = root && compactChartTitle(root, fallback.resolveFormula);
      const extracted = root && chartTable(root, slide.page, node.box, locator + '/chart', {
        resolveFormula: fallback.resolveFormula,
      });
      const table = extracted?.table;
      if (table) {
        table.relatedPart = part;
        return { box: node.box, items: [this.table(slide, table)] };
      }
      const sourceNotes: string[] = [];
      if (root) {
        const formulas = collectOoxmlChartFormulas(root);
        if (formulas.length) sourceNotes.push(`refs: ${formulas.slice(0, 3).join(', ')}`);
        if (fallback.sourceWorkbookPart) sourceNotes.push(`workbook ${basenameOfTarget(fallback.sourceWorkbookPart)}`);
      }
      const extraSuffix = sourceNotes.length ? `; ${sourceNotes.join('; ')}` : '';
      const marker = this.marker(slide, node, 'chart', `[chart${title ? ': ' + title : ''}; values unavailable${extraSuffix}]`);
      return { box: node.box, items: [marker] };
    }
    const diagramId = diagramRelationship(element);
    if (diagramId) {
      const reference = slide.relationships.get(diagramId);
      const relation = reference && pptxRelationshipKind(reference) === 'diagramData' ? reference : undefined;
      const root = relation && await this.optionalXml(slide.page, relation, 'diagram data', 'dataModel', DGM);
      const part = this.pkg.target(relation);
      if (root && part) await this.relatedSymbols(slide, root, part);
      if (!root && !relation) this.optionalUnavailable(slide.page, 'diagram data', locator);
      const diagramOpts = {
        maxDepth: this.config.maxNestingDepth,
      };
      let outline = root && diagramOutline(root, diagramOpts);
      let drawingRel: XlsxRelationship | undefined;
      if (root && part) {
        try {
          drawingRel = diagramCompanion(root, await this.pkg.relations(part), slide.relationships);
        } catch (error) {
          if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
          this.optionalUnavailable(slide.page, 'diagram relationships', part);
        }
      }
      const drawingRoot = drawingRel ? await this.optionalXml(slide.page, drawingRel, 'diagram drawing', 'drawing', DSP) : undefined;
      if (drawingRoot) {
        outline = enrichOoxmlDiagramWithDrawing(outline, drawingRoot, paragraph => paragraphText(paragraph), diagramOpts);
      }
      if (outline?.truncated) this.warnings.add(`PPTX_DIAGRAM_LIMIT: slide ${slide.page} ${locator} exceeds the SmartArt reading budget.`);
      if (outline) slide.diagramSubjects?.set(node.shapeId, diagramSubjects(outline, root));
      const reading = diagramReading(outline, { mermaidMaxLineChars: this.config.readMaxLineLength });
      const items: PptxItem[] = [this.marker(slide, node, 'diagram', reading.header, reading.visual)];
      const source = part ?? locator + '/diagram';
      if (reading.mermaid) {
        items.push(this.text(slide, 'object_marker', reading.mermaid.join('\n'), node.box,
          `${source}#mermaid`, 'body', { generated: true, diagram: 'outline' }));
      }
      for (const { ordinal, marker, text, depth } of reading.rows) {
        items.push(this.text(slide, 'list_item', text, node.box, `${source}#point-${ordinal}`, 'body', { marker, depth }));
      }
      return { box: node.box, items };
    }
    return { box: node.box, items: [this.marker(slide, node, 'drawing', '[drawing]')] };
  }

  private async blocks(slide: Slide, nodes: PptxShapeNode[], top = false): Promise<Block[]> {
    const blocks: Block[] = [];
    for (let index = 0; index < nodes.length; index++) {
      const node = nodes[index]!;
      let block: Block | undefined;
      const math = this.compatibility.mathObject(node.element);
      if (math) {
        const formula = this.text(slide, 'paragraph', '$' + math.text + '$', node.box, math.sourceId);
        formula.placedShape = shapeLocator(slide, node);
        const preview = isXml(node.element, P, 'pic') ? this.pictureBlock(slide, node).items?.[0] as PptxPicture | undefined : undefined;
        if (preview) {
          preview.equationPreview = math.complete ? 'complete' : 'partial';
          if (math.complete) slide.equationPreviews.set(formula, preview.self_ref!);
        }
        block = { box: node.box, items: preview ? [formula, preview] : [formula] };
      } else if (node.isGroup) {
        const grid = node.gridTrusted && detectShapeGrid(node, slide.slideNumber);
        if (grid) block = this.gridBlock(slide, node, grid);
        else {
          const children = await this.blocks(slide, node.children);
          if (children.length) block = { box: node.box ?? union(children.map(child => child.box)), children };
        }
      } else if (isXml(node.element, P, 'graphicFrame')) block = await this.frameBlock(slide, node);
      else if (isXml(node.element, P, 'pic')) {
        block = this.pictureBlock(slide, node);
        const picture = block.items?.[0];
        if (picture?.label === 'picture' && block.items?.length === 1 && !picture.modelPreview && !node.hidden) {
          const saved = await pictureLatex(node.element, slide.relationships, this.pictures, relation =>
            this.optionalXml(slide.page, relation, 'equation tags', 'tagLst'));
          const emf = !saved && !pictureCaption(picture) ? this.pictures.metafileText(picture, this.normalized) : undefined;
          const value = saved?.text ?? emf?.text;
          if (value) {
            const text = this.text(slide, 'paragraph', value, node.box, picture.sourceObject + (saved ? '/latex' : '/emf'));
            if (saved) text.prov[0]!.savedFormula = { part: saved.part, picture: picture.self_ref, cropped: saved.cropped };
            if (emf) text.prov[0]!.metafileText = { picture: picture.self_ref, part: emf.part, crop: emf.crop,
              textOffsets: emf.textOffsets, equations: emf.equations, rules: emf.rules, illustrated: emf.illustrated };
            if (emf?.accentColors) text.accentColors = emf.accentColors;
            if (emf?.illustrated) block.items = [text, picture];
            else {
              picture.equationPreview = 'complete';
              slide.equationPreviews.set(text, picture.self_ref);
              block.items = [text];
            }
            if (value.startsWith('$') && value.endsWith('$')) block.formula = text;
            else block.text = text;
          }
        }
      }
      else block = this.textBlock(slide, node);
      const binding = this.compatibility.embeddedObject(node.element);
      if (node.hidden && block) {
        const markHidden = (target: Block) => {
          for (const item of target.items ?? []) {
            (item as { content_layer: string }).content_layer = 'hidden';
            if (item.label !== 'table') {
              item.hiddenReason = node.inheritedHidden ? 'group-hidden' : 'shape-hidden';
              if (node.shapeName && !item.shapeName) item.shapeName = node.shapeName;
            }
          }
          for (const childBlock of target.children ?? []) markHidden(childBlock);
        };
        markHidden(block);
      } else if (top && block && node.box && node.gridTrusted && isXml(node.element, P, 'sp') && !binding) {
        const box = node.box;
        const laterCovers: PptxBox[] = [];
        for (let next = index + 1; next < nodes.length && laterCovers.length < 64; next++) {
          const candidate = nodes[next]!;
          if (!candidate.hidden && candidate.box && intersectsBox(candidate.box, box) && !this.compatibility.mathObject(candidate.element)
            && isOpaqueCover(candidate, element => this.pictures.opaque(element, slide.relationships))) laterCovers.push(candidate.box);
        }
        if (coveredByOpaqueRects(box, laterCovers)) {
          for (const item of block.items ?? []) {
            if (item.label !== 'table' && item.label !== 'picture') {
              item.occluded = true;
              item.content_layer = 'hidden';
              item.hiddenReason = 'occluded';
              if (node.shapeName && !item.shapeName) item.shapeName = node.shapeName;
            }
          }
        } else if (laterCovers.length) {
          const inset = (box[2] - box[0]) * 0.1;
          if (coveredByOpaqueRects([box[0] + inset, box[1], box[2] - inset, box[3]], laterCovers)) {
            for (const item of block.items ?? []) {
              if (item.label !== 'table' && item.label !== 'picture' && !item.generated) item.partlyOccluded = true;
            }
          }
        }
      }
      const nodeProps = child(child(node.element, P, 'nvPicPr') ?? child(node.element, P, 'nvGraphicFramePr'), P, 'cNvPr');
      const hostTitle = (get(nodeProps, 'title') || get(nodeProps, 'descr') || get(nodeProps, 'name') || undefined)?.replace(/[\u0000-\u001f\u007f]+/gu, ' ').trim().slice(0, 120) || undefined;
      const saved = binding && !binding.equation && !binding.icon && !node.hidden && block?.items?.length === 1 && block.items[0]?.label === 'picture'
        ? block.items[0] : undefined;
      const kind = saved && previewName(binding?.program);
      const embedded = binding && await this.embeddedDocuments.read(binding, slide.relationships, slide.page,
        shapeLocator(slide, node), this.warnings, this.originalNameHints.get(node.element), hostTitle, !!kind);
      if (saved && kind && !embedded) {
        saved.previewName = kind;
        if (!this.normalized) saved.previewLabels = this.pictures.drawingLabels(saved);
      }
      const relationship = slide.embeddedWords.get(node.element);
      const document = embedded?.document;
      if (relationship && !embedded?.fragment && (!document || document.format === 'docx' && !document.wrapper)) {
        const table = await this.embeddedWords.table(relationship, slide.relationships.get(relationship), slide.page,
          node.box, shapeLocator(slide, node), this.warnings);
        if (table) {
          const preview = block?.items?.find(item => item.label === 'picture') ?? this.marker(slide, node, 'embedded-word',
            '[embedded Word layout]');
          block = { box: node.box, items: [this.table(slide, table), preview] };
        }
      }
      if (embedded?.charts && (document || embedded.charts.length)) {
        block = await this.embeddedDocumentBlock(slide, node, embedded, block);
      } else if (embedded?.fragment && binding) {
        block = await this.fragmentBlock(slide, node, embedded.fragment, {
          part: embedded.relatedPart, relationshipId: binding.relationshipId,
        }, block);
      } else if (binding && (embedded?.unsupportedChart || /^Excel\.Chart(?:\.\d+)?$/i.test(binding.program))) {
        const preview = block?.items?.filter(item => item.label === 'picture') ?? [];
        const chartTitleText = embedded?.unsupportedChart && embedded.chartTitle ? `: ${embedded.chartTitle}` : '';
        const seriesText = embedded?.unsupportedChart && embedded.seriesLabels?.length
          ? `; series: ${embedded.seriesLabels.slice(0, 6).join(', ')}`
          : '';
        const marker = this.text(slide, 'object_marker', `[embedded Excel chart${chartTitleText}${seriesText}]`,
          node.box, binding.sourceId, 'body', { generated: true, ...(!preview.length && { visualDetail: true }) });
        this.optionalUnavailable(slide.page, 'embedded Excel chart data', embedded?.relatedPart ?? shapeLocator(slide, node));
        block = { box: node.box, items: [marker, ...preview] };
      }
      if (block) {
        const text = block.items?.find((item): item is PptxText =>
          (item.label === 'paragraph' || item.label === 'list_item') && !item.generated);
        const standalone = !math && isXml(node.element, P, 'sp') && standalonePptxEquation(node);
        if (text && (math?.complete || standalone && !standalone.empty && !MATH_GAP_LABEL.test(text.text))) {
          const projection = standaloneFormula(text.text);
          if (text.text !== projection) text.readingText = projection;
          block.formula = text;
        } else if (text && !math && !standalone && !binding && isXml(node.element, P, 'sp')) {
          const withSlots = block.items?.filter((item): item is PptxText =>
            item.label === 'paragraph' && !item.generated && / {4,}\S/u.test(item.text));
          if (withSlots && withSlots.length > 1) block.paragraphs = withSlots;
          else block.text = withSlots?.[0] ?? text;
        }
        block.node = node;
        blocks.push(block);
      }
    }
    return blocks;
  }

  private async notes(slide: Slide): Promise<PptxText | undefined> {
    const relation = firstRelationship(slide.relationships, 'notesSlide');
    if (!relation) return;
    const root = await this.optionalXml(slide.page, relation, 'speaker notes', 'notes');
    const part = this.pkg.target(relation);
    if (!root || !part) return;
    const relationships = await this.pkg.relations(part);
    const styles = await this.styleParts.notes(slide.page, part, relationships);
    await this.compatibility.normalize(root, part, slide.page, id => this.pictures.available(id, relationships), undefined, styles);
    const body = children(shapeTreeElement(root), P, 'sp')
      .find(shape => placeholderType(placeholderOf(shape)) === 'body');
    const text = children(child(body, P, 'txBody'), A, 'p').map(paragraph => paragraphText(paragraph, '\n', slide.slideNumber)).join('\n');
    if (text.trim()) return this.text(slide, 'text', text, null, part + '#notes', 'notes');
  }

  private async authorNames(page: number): Promise<Map<string, string>> {
    if (this.authors) return this.authors;
    this.authors = new Map();
    for (const relation of this.pkg.directory.relations.values()) {
      if (!['authors', 'commentAuthors'].includes(pptxRelationshipKind(relation) ?? '') || relation.external) continue;
      const root = await this.optionalXml(page, relation, 'comment authors');
      if (!root) continue;
      for (const node of descendants(root)) {
        if (!AUTHOR_NAMES.has(node.local)) continue;
        const id = get(node, 'id'), name = get(node, 'name');
        if (id && name) this.authors.set(id, name);
      }
    }
    return this.authors;
  }

  private async comments(slide: Slide, items: PptxItem[]): Promise<void> {
    for (const relation of slide.relationships.values()) {
      if (pptxRelationshipKind(relation) !== 'comments' || relation.external) continue;
      const root = await this.optionalXml(slide.page, relation, 'comments');
      const part = this.pkg.target(relation);
      if (!root || !part) continue;
      projectSymbols(root, part, this.compatibility.audit, slide.page, await this.styleParts.owned(part));
      let number = 0;
      for (const comment of descendants(root)) {
        if (!OPTIONAL_COMMENT_NAMES.has(comment.local)) continue;
        number++;
        const plain = localChild(comment, 'text'), body = localChild(comment, 'txBody');
        const text = plain?.text.trim() ?? (body
          ? Array.from(descendants(body, A, 'p'), paragraph => paragraphText(paragraph).trim()).filter(Boolean).join(' ') : '');
        const authorId = get(comment, 'authorId'), author = authorId && (await this.authorNames(slide.page)).get(authorId);
        const created = get(comment, 'dt') || get(comment, 'created') || get(comment, 'createdDate');
        if (!text && !author && !created) continue;
        items.push(this.text(slide, 'comment', text, null, `${part}#comment-${number}`, 'notes',
          { ...(author && { author }), ...(created && { created }) }));
      }
    }
  }

  private async originalOleBlocks(slide: Slide, root: XmlNode, shapes: readonly PptxShapeNode[], original: OriginalPptSlide,
    pairing: ReturnType<typeof matchOriginalPptSlide>): Promise<Block[]> {
    const blocks: Block[] = [];
    const positioned = positionOriginalPptOle(shapes, original.ole ?? []);
    let effectivePairing: Record<string, unknown> | undefined = pairing;
    if (!effectivePairing && positioned.length >= 2 && !original.slide.bodies.some(body => body.text.trim().length >= MIN_PPT_SLIDE_PAIRING_TEXT)) {
      const verifiedGeometry = positioned.every(({ target, issue, placement }) => target && !issue && placement.data &&
        (isXml(target.element, P, 'pic') || standalonePptxEquation(target)
          || this.compatibility.mathObject(target.element) || this.compatibility.embeddedObject(target.element)));
      const shortMatch = verifiedGeometry && matchOriginalPptSlide(root, original.slide, 1);
      if (shortMatch) {
        effectivePairing = { basis: 'ole-geometry-correspondence', matchedOleCount: positioned.length, shortTextMatch: shortMatch };
      }
    }
    let unverifiedOleCount = 0;
    const leaves = Array.from(leafPptxShapes(shapes));
    for (const { placement, bounds, target, issue } of positioned) {
      this.pkg.check();
      const source = originalPptOleEvidence(placement);
      const targetLocator = target && shapeLocator(slide, target);
      const audit: Record<string, unknown> = { source, ...(effectivePairing && { pairing: effectivePairing }), ...(targetLocator && { normalizedShape: targetLocator }) };
      this.originalOleAudit.push(audit);
      if (!effectivePairing || !bounds || issue || !placement.data) {
        audit.resolution = issue ?? placement.issue ?? 'slide-correspondence-unverified';
        if (!effectivePairing && placement.data && isEquationProgram(placement.program)) unverifiedOleCount++;
        continue;
      }
      if (!target && leaves.some(shape => shape.box && similarPptxObjectBounds(bounds, shape.box) &&
        (isXml(shape.element, P, 'pic') || standalonePptxEquation(shape) || this.compatibility.mathObject(shape.element)
          || this.compatibility.embeddedObject(shape.element)))) {
        audit.resolution = 'normalized-position-unverified';
        continue;
      }
      const { data, program, sourceId } = placement;
      const relationshipId = `exOleObj:${placement.id}:${placement.persistId}`;
      const node: PptxShapeNode = target ?? { element: root, shapeId: placement.shapeId, box: bounds, gridTrusted: true,
        isGroup: false, children: [] };
      const normalizedOle = target && this.compatibility.mathObject(target.element);
      const normalized = normalizedOle ? { text: normalizedOle.text, empty: false, run: undefined } : target && standalonePptxEquation(target);
      const normalizedObject = target && this.compatibility.embeddedObject(target.element);
      const nameHint = target && normalizedObject && original.oleNames?.get(sourceId);
      if (nameHint) this.originalNameHints.set(target.element, nameHint);
      const normalizedEquation = normalizedObject && normalizedObject.equation && !normalizedObject.formulaFragment;
      const occupied = target && !isXml(target.element, P, 'pic') && !normalized && !normalizedEquation;
      const math = await this.embeddedMath.readPayload({ data, program, relatedPart: 'PowerPoint Document', evidence: { sourceId } });
      if (math?.equation) {
        const { text, verifiedEquation } = originalPptOleMathText(math);
        audit.math = { status: math.status, ...math.evidence };
        if (normalized) audit.normalizedText = normalized.text;
        if (text) audit.sourceText = text;
        if (text && normalized?.text === text) {
          audit.resolution = 'agreed';
        } else if (text && (normalized ? normalized.empty || verifiedEquation : !occupied)) {
          audit.resolution = target ? 'recovered-at-normalized-shape' : 'recovered-at-source-position';
          if (target) this.compatibility.originalEquation(target.element, sourceId, text, verifiedEquation, normalized?.run);
          else blocks.push({ box: bounds, items: [this.text(slide, 'paragraph', `$${text}$`, bounds, sourceId)] });
        } else if (math.formulaFragment && (!normalized || normalized.empty) && !occupied) {
          const { fragment, relatedPart } = math.formulaFragment;
          audit.resolution = 'recovered-source-fragment';
          blocks.push(await this.fragmentBlock(slide, node, fragment, { part: relatedPart, relationshipId }));
        } else {
          audit.resolution = normalized ? 'retained-normalized-equation' : 'source-equation-unavailable';
        }
        if (math.status === 'partial' && !verifiedEquation) {
          this.warnings.add(`MATH_OBJECT_PARTIAL: slide ${slide.page} ${sourceId} has unresolved original equation evidence.`);
        }
        continue;
      }
      if (target && (occupied || normalizedObject || normalized)) {
        audit.resolution = 'retained-normalized-object';
        continue;
      }
      const part = `PowerPoint Document#storage-${placement.storage?.offset ?? placement.persistId}`;
      const embedded = await this.embeddedDocuments.readOriginal({ data, program, sourceId, relationshipId, relatedPart: part },
        slide.page, sourceId, this.warnings);
      if (embedded?.charts && (embedded.document || embedded.charts.length)) {
        audit.resolution = embedded.document ? 'recovered-source-document' : 'recovered-source-charts';
        const block = await this.embeddedDocumentBlock(slide, node, embedded);
        if (block) blocks.push(block);
      } else if (embedded?.fragment) {
        audit.resolution = 'recovered-source-fragment';
        blocks.push(await this.fragmentBlock(slide, node, embedded.fragment, { part: embedded.relatedPart, relationshipId }));
      } else if (embedded?.unsupportedChart) {
        audit.resolution = 'recovered-source-chart-marker';
        const chartTitleText = embedded.chartTitle ? `: ${embedded.chartTitle}` : '';
        const seriesText = embedded.seriesLabels?.length ? `; series: ${embedded.seriesLabels.slice(0, 6).join(', ')}` : '';
        const marker = this.text(slide, 'object_marker', `[embedded chart${chartTitleText}${seriesText}]`, bounds,
          sourceId, 'body', { generated: true, visualDetail: true });
        blocks.push({ box: bounds, items: [marker] });
      } else audit.resolution = 'source-object-uninterpreted';
    }
    if (unverifiedOleCount > 0) {
      this.warnings.add(`PPTX_OLE_SLIDE_UNVERIFIED: slide ${slide.page} has ${unverifiedOleCount} original OLE object(s) with unverified slide correspondence; inspect the slide image.`);
    }
    return blocks;
  }

  async read(page: number, part: string, original?: OriginalPptSlide):
    Promise<{ page: PptxPage; structure: PptxStructure; items: PptxItem[]; equationPreviews: ReadonlyMap<PptxText, string> }> {
    const root = await this.pkg.xml(part, 'sld');
    const hidden = hiddenSlide(root.ns, root.local, get(root, 'show'));
    const relationships = await this.pkg.relations(part);
    const { styles, theme, layout, master } = await this.styleParts.slide(page, part, relationships);
    let originalPairing: ReturnType<typeof matchOriginalPptSlide>;
    const embeddedWords = await this.compatibility.normalize(root, part, page, id => this.pictures.available(id, relationships),
      binding => this.embeddedMath.read(binding, relationships), styles, original && (selected => {
        if (original.ole?.length) originalPairing = matchOriginalPptSlide(selected, original.slide);
        return matchOriginalPptText(selected, original.slide, original.fonts);
      }));
    const record: PptxPage = { page_no: page, ...(this.pkg.directory.size && { size: this.pkg.directory.size }),
      sourcePart: part, sourceSlide: page, ...(hidden && { hidden }) };
    if (!this.normalized) {
      const limit = Math.min(this.config.maxInputBytes, this.config.maxArtifactBytes, this.config.maxUncompressedBytes);
      const media = await officeMedia(relationships.values(), part => {
        const name = this.pkg.archive.physicalName(part);
        const bytes = name ? this.pkg.archive.size(name) : undefined;
        return name && bytes !== undefined ? { name, bytes } : undefined;
      }, name => this.pkg.archive.read(name, limit), limit, this.checkedMedia);
      if (media.length) record.media = media;
    }
    const structure: PptxStructure = { pages: { [page]: record }, texts: [], tables: [], pictures: [] };
    const slide: Slide = { page, slideNumber: page + this.pkg.directory.firstSlideNumber - 1,
      part, relationships, embeddedWords, styles, theme, bullets: new PptxSymbolAudit(this.compatibility.audit),
      media: new Map(record.media?.map((item, i) => [item.part, { item, ordinal: i + 1 }])),
      links: new Map(), furniture: [], equationPreviews: new Map(), paragraphPreviews: 0, structure };
    const tree = shapeTreeElement(root);
    const items: PptxItem[] = [];
    if (tree) {
      const shapes = shapeTree(tree, [layout?.root, master?.root]);
      const timing = slideTiming(root, shapes);
      if (timing?.effects) slide.diagramSubjects = new Map();
      record.inventory = slideInventory(shapes, record.size, relationships.values(), target => this.pkg.archive.has(target),
        element => this.compatibility.modelPreview(element) ?? qattr(this.compatibility.inkSource(element), R, 'id'));
      if (firstRelationship(relationships, 'customXml')) slide.sourcePictures = new Map();
      const recovered = original?.ole?.length ? await this.originalOleBlocks(slide, root, shapes, original, originalPairing) : [];
      this.appendOrdered(slide, positionMath([...(await this.blocks(slide, shapes, true)), ...recovered]), items, true);
      if (slide.sourcePictures?.size) {
        const plans = await slideInk(this.pkg, shapes, relationships, slide.sourcePictures, el => this.compatibility.inkSource(el));
        for (const { layer, placements, box } of plans) {
          const sourceOrdinal = structure.pictures.length + 1;
          const picture: PptxPicture = { self_ref: `#/pictures/${this.pictureCount}`, label: 'picture', content_layer: 'body',
            sourceObject: `${slide.part}#ink-${sourceOrdinal}`, sourceOrdinal, prov: [pptxProvenance(page, box)], inkLayer: layer };
          if (this.pictures.addLayer(slide.part, picture, placements)) {
            this.pictureCount++;
            structure.pictures.push(picture);
          }
        }
      }
      inspectSlideLayout(record, shapes, structure.tables, structure.texts, {
        colors: diagramColors(theme?.colors, root, layout?.root, master?.root, theme?.formats),
      });
      placeOutlines(record, structure);
      bindPictureGaps(record, structure, leafPptxShapes(shapes));
      const graph = record.shapeGraph;
      if (graph) nameGraphFigures(graph, structure);
      if (timing) record.timing = timing;
      if (timing?.effects) {
        timingSubjects(timing, record, structure, slide.diagramSubjects, this.config.readMaxLineLength);
        if (isInlineTimingSignificant(timing)) {
          const label = timingMarker(timing, page, this.config.readMaxLineLength);
          items.push(this.text(slide, 'object_marker', label, null, 'slide:' + page + ':timing', 'body', { generated: true, slideDetail: { field: 'timing' } }));
        }
      }
      let represented = false;
      if (graph) {
        const entries = slideConnections(graph, page, this.config.readMaxLineLength);
        if (entries.some(entry => entry.complete)) {
          const links = new Set(graph.edges.map(edge => edge.sourceObject));
          represented = !!record.diagramShapes?.every(shape => links.has(shape.sourceObject));
        }
        for (const [index, { text, diagram, diagramMembers, slideDetail }] of entries.entries()) {
          items.push(this.text(slide, 'object_marker', text, null,
            `slide:${page}:connections:${index}`, 'body', { generated: true, slideDetail, diagramMembers, diagram: diagram ?? 'connection-note' }));
        }
      }
      if (record.diagramShapes?.length && !represented) this.warnings.add(
        `PPTX_DIAGRAM_LAYOUT: slide ${page} contains diagram shapes and positioned text; inspect the slide image.`);
    }
    if (record.media) {
      const linked = new Set(structure.texts.map(item => item.media?.sourcePart));
      for (const [i, file] of record.media.entries()) {
        if (linked.has(file.part)) continue;
        const media = { kind: file.kind, sourcePart: file.part,
          ...(file.unavailable ? { unavailable: file.unavailable } : { route: mediaPath(file, i + 1, page) }) };
        items.push(this.text(slide, 'object_marker', mediaMarker(media), null,
          `slide:${page}/media/${i + 1}`, 'body', { generated: true, media }));
      }
    }
    const notes = await this.notes(slide);
    slide.bullets.finish();
    if (notes) items.push(notes);
    await this.comments(slide, items);
    if (slide.links.size) record.links = [...slide.links.values()];
    for (const item of slide.furniture) items.push(item);
    return { page: record, structure, items, equationPreviews: slide.equationPreviews };
  }
}
