import { chartTable, chartTitle } from './pptx-charts.js';
import { isObjectMarker, PptxCompatibility } from './pptx-compat.js';
import { diagramOutline, diagramRelationship } from './pptx-diagrams.js';
import { DocumentError } from './errors.js';
import { PptxEmbeddedWords } from './pptx-embedded-word.js';
import { shapeTree, union } from './pptx-geometry.js';
import { hiddenSlide, PptxPackage, pptxRelationshipKind } from './pptx-package.js';
import { PptxPictures } from './pptx-pictures.js';
import { readingOrder } from './pptx-reading-order.js';
import { detectShapeGrid } from './pptx-shape-grid.js';
import { nativeTable, tableCell, tableRecord } from './pptx-tables.js';
import { furnitureEvidence, isTitle, ListStyles, paragraphText, placeholderOf, placeholderType,
  shapeNonvisual, shapeParagraphs, shapeTreeElement } from './pptx-text.js';
import { pptxProvenance } from './pptx-types.js';
import type { PptxBox, PptxItem, PptxPage, PptxPicture, PptxShapeNode, PptxStructure, PptxTable, PptxText } from './pptx-types.js';
import { A, C, P, R, child, children, descendants, get, isXml, qattr } from './pptx-xml.js';
import type { XmlNode } from './word-xml.js';
import type { XlsxRelationship } from './xlsx-opc.js';

const MAX_MARKER_TITLE_CHARS = 120;
const SHARED_XML_BYTES = 2 * 1024 ** 2;
const CHART_EX = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const OPTIONAL_COMMENT_NAMES = new Set(['cm', 'comment', 'reply']);
const AUTHOR_NAMES = new Set(['cmAuthor', 'author']);
type Grid = NonNullable<ReturnType<typeof detectShapeGrid>>;
type TextFacts = Partial<Pick<PptxText, 'marker' | 'depth' | 'furniture' | 'author' | 'created'>>;

interface Block { box: PptxBox | null; items?: PptxItem[]; children?: Block[]; title?: boolean }
interface Slide {
  page: number;
  slideNumber: number;
  part: string;
  relationships: ReadonlyMap<string, XlsxRelationship>;
  embeddedWords: ReadonlyMap<XmlNode, string>;
  styles: ListStyles;
  furniture: PptxText[];
  structure: PptxStructure;
}

function localChild(node: XmlNode, name: string): XmlNode | undefined {
  return node.children.find(item => item.local === name);
}

function appendOrdered(blocks: Block[], items: PptxItem[], top = false): void {
  const placed: Block[] = [];
  for (const block of blocks) {
    if (top && block.title) {
      for (const item of block.items ?? []) items.push(item);
    } else placed.push(block);
  }
  for (const index of readingOrder(placed.map(block => block.box))) {
    const block = placed[index]!;
    if (block.children) appendOrdered(block.children, items);
    else for (const item of block.items ?? []) items.push(item);
  }
}

function firstRelationship(relationships: ReadonlyMap<string, XlsxRelationship>, kind: string): XlsxRelationship | undefined {
  for (const relation of relationships.values()) if (!relation.external && pptxRelationshipKind(relation) === kind) return relation;
}

function shapeLocator(slide: Slide, node: PptxShapeNode): string { return `${slide.part}#shape-${node.shapeId}`; }

function compactChartTitle(root: XmlNode): string {
  let title = '', scalars = 0;
  for (const scalar of chartTitle(root).replace(/\s+/gu, ' ')) {
    title += scalar;
    if (++scalars === MAX_MARKER_TITLE_CHARS) break;
  }
  return title.trimEnd();
}

export class PptxSlideReader {
  readonly compatibility = new PptxCompatibility();
  readonly warnings = new Set<string>();
  readonly layers = new Set<PptxText['content_layer']>();
  shapeGrids = 0;
  private textCount = 0;
  private tableCount = 0;
  private pictureCount = 0;
  private authors?: Map<string, string>;
  private sharedBytes = 0;
  private readonly shared = new Map<string, { root: XmlNode; bytes: number; master?: XlsxRelationship }>();

  constructor(private readonly pkg: PptxPackage, private readonly pictures: PptxPictures,
    private readonly embeddedWords: PptxEmbeddedWords) {}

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

  private marker(slide: Slide, node: PptxShapeNode, kind: string, text: string): PptxText {
    return { self_ref: `slide:${slide.page}:shape:${node.shapeId}:${kind}`, label: 'object_marker',
      content_layer: 'body', text, prov: [pptxProvenance(slide.page, node.box)], generated: true };
  }

  private optionalUnavailable(page: number, kind: string, part: string): void {
    this.warnings.add(`PPTX_PART_UNAVAILABLE: slide ${page} could not read ${kind} part ${part}.`);
  }

  private async optionalXml(page: number, relation: XlsxRelationship, kind: string, rootName?: string): Promise<XmlNode | undefined> {
    const part = this.pkg.target(relation);
    if (!part) {
      this.optionalUnavailable(page, kind, relation.target);
      return;
    }
    try { return await this.pkg.xml(part, rootName); }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
      this.optionalUnavailable(page, kind, part);
    }
  }

  private async sharedXml(page: number, relation: XlsxRelationship, name: 'sldLayout' | 'sldMaster') {
    const part = this.pkg.target(relation);
    if (!part) {
      this.optionalUnavailable(page, name, relation.target);
      return;
    }
    const cached = this.shared.get(part);
    if (cached) {
      this.shared.delete(part);
      this.shared.set(part, cached);
      return cached;
    }
    const root = await this.optionalXml(page, relation, name, name);
    if (!root) return;
    const bytes = this.pkg.archive.size(part) ?? SHARED_XML_BYTES;
    const result = { root, bytes, master: name === 'sldLayout'
      ? firstRelationship(await this.pkg.relations(part), 'slideMaster') : undefined };
    if (bytes <= SHARED_XML_BYTES) {
      while (this.sharedBytes + bytes > SHARED_XML_BYTES) {
        const oldest = this.shared.entries().next().value!;
        this.shared.delete(oldest[0]);
        this.sharedBytes -= oldest[1].bytes;
      }
      this.shared.set(part, result);
      this.sharedBytes += bytes;
    }
    return result;
  }

  private textBlock(slide: Slide, node: PptxShapeNode): Block | undefined {
    const paragraphs = shapeParagraphs(node.element, slide.styles, slide.slideNumber);
    if (!paragraphs.length) return;
    if (isObjectMarker(node.element)) return { box: node.box, items: [this.marker(slide, node, 'embedded-object', paragraphs[0]!.text)] };
    const locator = shapeLocator(slide, node), title = isTitle(node.element);
    const items: PptxText[] = [], heading: typeof paragraphs = [];
    for (const paragraph of paragraphs) {
      const source = `${locator}/paragraph-${paragraph.number}`;
      const evidence = furnitureEvidence(node.element, paragraph.element, slide.styles);
      if (evidence) {
        const bareNumber = evidence.kind === 'placeholder' && evidence.role === 'slide-number'
          && !child(paragraph.element, A, 'fld') && /^(?:[+-]?\d+|<number>)$/u.test(paragraph.text.trim());
        const text = bareNumber ? String(slide.slideNumber) : paragraph.text;
        slide.furniture.push(this.text(slide, 'paragraph', text, node.box, source, 'furniture', {
          furniture: { ...evidence, contentLayer: 'furniture', sourceObject: source, slideNumber: slide.slideNumber },
        }));
      } else if (title && !paragraph.isList) heading.push(paragraph);
      else if (paragraph.isList) items.push(this.text(slide, 'list_item', paragraph.text, node.box, source, 'body',
        { marker: paragraph.marker, depth: paragraph.depth }));
      else items.push(this.text(slide, 'paragraph', paragraph.text, node.box, source));
    }
    if (heading.length) items.unshift(this.text(slide, 'title', heading.map(value => value.text.trim()).join(' '), node.box,
      `${locator}/paragraph-${heading[0]!.number}`));
    if (items.length) return { box: node.box, items, title };
  }

  private pictureBlock(slide: Slide, node: PptxShapeNode): Block {
    const description = get(child(shapeNonvisual(node.element), P, 'cNvPr'), 'descr');
    const record: PptxPicture = { self_ref: `#/pictures/${this.pictureCount++}`, label: 'picture', content_layer: 'body',
      prov: [pptxProvenance(slide.page, node.box)], sourceObject: shapeLocator(slide, node),
      sourceOrdinal: slide.structure.pictures.length + 1, ...(description && { description }) };
    this.pictures.add(node.element, slide.relationships, slide.part, record);
    slide.structure.pictures.push(record);
    this.layers.add('body');
    return { box: node.box, items: [record] };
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

  private async frameBlock(slide: Slide, node: PptxShapeNode): Promise<Block> {
    const element = node.element, locator = shapeLocator(slide, node);
    const graphic = child(child(element, A, 'graphic'), A, 'graphicData');
    if (child(graphic, A, 'tbl')) {
      const source = locator + '/table';
      if (!node.gridTrusted) this.warnings.add(`TABLE_GEOMETRY_UNVERIFIED: slide ${slide.page} ${source} has no verified axis-aligned cell coordinates for positioned text association.`);
      return { box: node.box, items: [this.table(slide,
        nativeTable(element, slide.page, node.box, source, node.gridTrusted, slide.relationships, slide.slideNumber))] };
    }
    const chart = child(graphic, C, 'chart') ?? child(graphic, CHART_EX, 'chart');
    if (chart) {
      const reference = slide.relationships.get(qattr(chart, R, 'id') ?? '');
      const kind = reference && pptxRelationshipKind(reference);
      const relation = kind === 'chart' || kind === 'chartEx' ? reference : undefined;
      const root = relation && await this.optionalXml(slide.page, relation, 'chart');
      if (!root && !relation) this.optionalUnavailable(slide.page, 'chart', locator);
      const title = root && compactChartTitle(root);
      const marker = this.marker(slide, node, 'chart', `[chart${title ? ': ' + title : ''}; view="image" page=${slide.page}]`);
      const table = root && chartTable(root, slide.page, node.box, locator + '/chart');
      if (table) table.relatedPart = this.pkg.target(relation);
      return { box: node.box, items: table ? [marker, this.table(slide, table)] : [marker] };
    }
    const diagramId = diagramRelationship(element);
    if (diagramId) {
      const reference = slide.relationships.get(diagramId);
      const relation = reference && pptxRelationshipKind(reference) === 'diagramData' ? reference : undefined;
      const root = relation && await this.optionalXml(slide.page, relation, 'diagram data');
      if (!root && !relation) this.optionalUnavailable(slide.page, 'diagram data', locator);
      const outline = root && diagramOutline(root);
      if (outline?.truncated) this.warnings.add(`PPTX_DIAGRAM_LIMIT: slide ${slide.page} ${locator} exceeds the SmartArt reading budget.`);
      const items: PptxItem[] = [this.marker(slide, node, 'diagram',
        `[diagram${outline?.points.length ? ': text only' : ''}; view="image" page=${slide.page}]`)];
      const source = this.pkg.target(relation) ?? locator + '/diagram';
      for (const point of outline?.points ?? []) items.push(this.text(slide, 'list_item', point.text, node.box,
        `${source}#point-${point.ordinal}`, 'body', { marker: '-', depth: point.depth }));
      return { box: node.box, items };
    }
    return { box: node.box, items: [this.marker(slide, node, 'drawing', `[drawing; view="image" page=${slide.page}]`)] };
  }

  private async blocks(slide: Slide, nodes: PptxShapeNode[]): Promise<Block[]> {
    const blocks: Block[] = [];
    for (const node of nodes) {
      let block: Block | undefined;
      if (node.isGroup) {
        const grid = node.gridTrusted && detectShapeGrid(node, slide.slideNumber);
        if (grid) block = this.gridBlock(slide, node, grid);
        else {
          const children = await this.blocks(slide, node.children);
          if (children.length) block = { box: node.box ?? union(children.map(child => child.box)), children };
        }
      } else if (isXml(node.element, P, 'graphicFrame')) block = await this.frameBlock(slide, node);
      else if (isXml(node.element, P, 'pic')) block = this.pictureBlock(slide, node);
      else block = this.textBlock(slide, node);
      const relationship = slide.embeddedWords.get(node.element);
      if (relationship) {
        const table = await this.embeddedWords.table(relationship, slide.relationships.get(relationship), slide.page,
          node.box, shapeLocator(slide, node), this.warnings);
        if (table) {
          const preview = block?.items?.find(item => item.label === 'picture') ?? this.marker(slide, node, 'embedded-word',
            `[embedded Word layout; view="image" page=${slide.page}]`);
          block = { box: node.box, items: [this.table(slide, table), preview] };
        }
      }
      if (block) blocks.push(block);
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
    await this.compatibility.normalize(root, part, slide.page, id => this.pictures.available(id, relationships));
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
      let number = 0;
      for (const comment of descendants(root)) {
        if (!OPTIONAL_COMMENT_NAMES.has(comment.local)) continue;
        number++;
        const plain = localChild(comment, 'text'), body = localChild(comment, 'txBody');
        const text = plain?.text.trim() ?? (body
          ? Array.from(descendants(body, A, 'p'), paragraph => paragraphText(paragraph).trim()).filter(Boolean).join(' ') : '');
        if (!text) continue;
        const authorId = get(comment, 'authorId'), author = authorId && (await this.authorNames(slide.page)).get(authorId);
        const created = get(comment, 'dt') || get(comment, 'created') || get(comment, 'createdDate');
        items.push(this.text(slide, 'comment', text, null, `${part}#comment-${number}`, 'notes',
          { ...(author && { author }), ...(created && { created }) }));
      }
    }
  }

  async read(page: number, part: string): Promise<{ page: PptxPage; structure: PptxStructure; items: PptxItem[] }> {
    const root = await this.pkg.xml(part, 'sld');
    const hidden = hiddenSlide(root.ns, root.local, get(root, 'show'));
    const relationships = await this.pkg.relations(part);
    const embeddedWords = await this.compatibility.normalize(root, part, page, id => this.pictures.available(id, relationships));
    const layoutRelation = firstRelationship(relationships, 'slideLayout');
    const layout = layoutRelation && await this.sharedXml(page, layoutRelation, 'sldLayout');
    const master = layout?.master && await this.sharedXml(page, layout.master, 'sldMaster');
    const styles = new ListStyles(root, layout?.root, master?.root, this.pkg.target(layoutRelation));
    const record: PptxPage = { page_no: page, ...(this.pkg.directory.size && { size: this.pkg.directory.size }),
      sourcePart: part, sourceSlide: page, ...(hidden && { hidden }) };
    const structure: PptxStructure = { schema: 'presentation-structure-v1', pages: { [page]: record }, texts: [], tables: [], pictures: [] };
    const slide: Slide = { page, slideNumber: page + this.pkg.directory.firstSlideNumber - 1,
      part, relationships, embeddedWords, styles, furniture: [], structure };
    const tree = shapeTreeElement(root);
    const items: PptxItem[] = [];
    if (tree) appendOrdered(await this.blocks(slide, shapeTree(tree, [layout?.root, master?.root])), items, true);
    const notes = await this.notes(slide);
    if (notes) items.push(notes);
    await this.comments(slide, items);
    for (const item of slide.furniture) items.push(item);
    return { page: record, structure, items };
  }
}
