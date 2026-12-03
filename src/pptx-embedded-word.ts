import { createHash } from 'node:crypto';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError, isSourceFailure, memoryFailure } from './errors.js';
import { sourceXmlPath } from './pptx-compat-tree.js';
import { pptxRelationshipKind, type PptxPackage } from './pptx-package.js';
import { tableCell, tableRecord } from './pptx-tables.js';
import type { PptxBox, PptxTable, PptxTableCell } from './pptx-types.js';
import type { DocumentConfig } from './service-types.js';
import { buildContext, excluded, integer } from './word-projection-core.js';
import type { Context, WordProjectedTableCell } from './word-projection-core.js';
import { projectWordTable } from './word-projection-model.js';
import { isWord } from './word-package.js';
import type { WordGraph, WordObject } from './word-types.js';
import { attr, nodePath, serializeXmlFragment, someNode, type XmlNode } from './word-xml.js';
import type { XlsxRelationship } from './xlsx-opc.js';

const MIB = 1024 ** 2;
const MAX_PACKAGE_BYTES = 8 * MIB;
const MAX_TOTAL_PACKAGE_BYTES = 32 * MIB;
const MAX_EXPANDED_BYTES = 16 * MIB;
const MAX_EMBEDDINGS = 256;
const MAX_TABLE_SLOTS = 200_000;
const INCOMPLETE_STRUCTURE = new Set(['TABLE_HMERGE_UNSUPPORTED', 'TABLE_MERGE_ORPHAN']);

interface WordTableSource { part: string; relationshipId?: string; fragment?: { sourcePath: number[]; currentDepth: number } }

function hasPageBreak(block: XmlNode): boolean {
  return someNode(block, node => isWord(node) && (
    node.local === 'lastRenderedPageBreak' || node.local === 'br' && attr(node, 'type') === 'page'
    || node.local === 'sectPr' && node !== block
    || node.local === 'pageBreakBefore' && !['0', 'false', 'off'].includes(attr(node, 'val')?.trim() ?? '')));
}

function sourceObject(source: WordTableSource, object: WordObject): string {
  const { part: wordPart, nodePath } = object.locator;
  const selectedPath = nodePath as number[];
  const path = (source.fragment ? [...source.fragment.sourcePath, ...selectedPath.slice(source.fragment.currentDepth)] : selectedPath).join('.');
  const part = source.fragment ? String(wordPart) : `${source.part}!/${String(wordPart)}`;
  return `${part}${path ? '#node-' + path : '#root'}`;
}

function incompleteStructure(ctx: Context, object: WordObject) {
  return ctx.issuesByOwner.get(object.sourceId)?.some(issue => INCOMPLETE_STRUCTURE.has(issue.code)) ?? false;
}

function embeddedCell(cell: WordProjectedTableCell, ctx: Context, source: WordTableSource, formulaId?: string) {
  let text = '', partial = incompleteStructure(ctx, cell.object);
  const readingAtoms: NonNullable<PptxTableCell['readingAtoms']> = [];
  const visuals = new Map<string, Record<string, unknown>>();
  for (const segment of cell.parts) {
    if (segment.structural === 'heading' || segment.hiddenRoute) continue;
    if (segment.revisionRoutes) { partial = true; continue; }
    if (segment.resourceLink) {
      const owner = ctx.objects.get(segment.ids.at(-1)!)!;
      const visual = segment.resourceLink.kind === 'preview' || ['picture', 'ole', 'object'].includes(owner.kind)
        || (ctx.issuesByOwner.get(owner.sourceId) ?? []).some(issue => issue.code === 'DRAWING_CONTENT_UNSUPPORTED');
      if (visual) {
        const locator = sourceObject(source, owner);
        visuals.set(locator, { sourceObject: locator });
      }
      if (!visual || owner.kind === 'equation' || segment.resourceLink.kind === 'preview' && segment.resourceLink.diagnostic) partial = true;
      continue;
    }
    if (segment.tableBlock) { partial = true; continue; }
    const start = text.length;
    text += segment.text;
    if (text.length > start && (segment.math || segment.scriptGroup)) readingAtoms.push({ start, end: text.length });
  }
  const formula = formulaId ? ctx.objects.get(formulaId) : undefined;
  return { cell: tableCell(cell.row - 1, cell.col - 1, text, cell.rowSpan, cell.colSpan, {
    sourceObject: sourceObject(source, cell.object), associationConfidence: 'source-cell-containment',
    ...(readingAtoms.length && { readingAtoms }),
    ...(formula && { formulaSource: sourceObject(source, formula) }),
    ...(visuals.size > 0 && { imageSources: [...visuals.values()] }),
  }), partial };
}

function projectTable(graph: WordGraph, source: WordTableSource, page: number, box: PptxBox | null,
  locator: string, maxObjects: number, warnings: Set<string>, pageBreak: boolean): PptxTable | undefined {
  const story = graph.stories.find(story => story.kind === 'body');
  const tables = graph.objects.filter(object => object.kind === 'table' && object.parentId === null
    && object.storyId === story?.id && !excluded(object));
  if (!tables.length) return;
  const warn = (source: string, message: string) => warnings.add(`PPTX_EMBEDDED_WORD_PARTIAL: slide ${page} ${source} ${message}`);
  if (tables.length !== 1 || pageBreak) {
    warn(locator, 'Word table visibility requires the saved preview or slide image.');
    return;
  }
  const object = tables[0]!;
  const tableSource = `${locator}/embedded-word/table-1`;
  const ctx = buildContext(graph, { uri: route => route, maxObjects });
  const projected = projectWordTable(object, ctx);
  const rows = (object.attributes.rows as unknown[]).length;
  const columns = Math.max(projected.columns, (object.attributes.gridWidths as unknown[]).length);
  const warnPartial = () => warn(tableSource, 'has Word table content that requires visual evidence.');
  if (!projected.validGrid || projected.unsupportedChild || !integer(rows) || !integer(columns) || rows * columns > MAX_TABLE_SLOTS
    || ctx.structuralRevisionSourceIds.has(object.sourceId)
    || projected.cells.some(cell => ctx.structuralRevisionSourceIds.has(cell.object.sourceId))) {
    warnPartial();
    return;
  }
  const evidence = projected.evidence.data!.table_cells!;
  const cells: PptxTableCell[] = [];
  let partial = projected.ambiguousMerge || incompleteStructure(ctx, object);
  for (const [index, cell] of projected.cells.entries()) {
    if (cell.continuation && cell.object.attributes.mergeOriginId) {
      partial ||= incompleteStructure(ctx, cell.object);
      continue;
    }
    const converted = embeddedCell(cell, ctx, source, evidence[index]?.formulaSource);
    cells.push(converted.cell);
    partial ||= converted.partial;
  }
  if (partial) warnPartial();
  return tableRecord(page, box, rows, columns, cells, tableSource, {
    relatedPart: source.part, geometryTrusted: false,
    embeddedWord: { ...(source.relationshipId && { relationshipId: source.relationshipId }), sourceObject: sourceObject(source, object),
      ...(source.fragment && { fragment: true }), ...(partial && { partial }) },
  });
}

export class PptxEmbeddedWords {
  private attempts = 0;
  private bytes = 0;
  private objects = 0;

  constructor(private readonly pkg: PptxPackage, private readonly config: DocumentConfig, private readonly signal?: AbortSignal) {}

  private admit(warnings: Set<string>): number | undefined {
    const maxObjects = this.config.maxWordObjects ?? DEFAULT_CONFIG.maxWordObjects;
    if (this.attempts >= MAX_EMBEDDINGS || this.objects >= maxObjects) {
      warnings.add('PPTX_EMBEDDED_WORD_LIMIT: embedded Word extraction reached the presentation budget.');
      return;
    }
    this.attempts++;
    return Math.min(maxObjects - this.objects, 100_000);
  }

  async fragment(root: XmlNode, source: WordTableSource, sha256: string | undefined, page: number, box: PptxBox | null,
    locator: string, warnings: Set<string>): Promise<PptxTable | undefined> {
    const maxObjects = this.admit(warnings);
    if (maxObjects === undefined) return;
    try {
      const { buildWordTableFragment } = await import('./word-graph-build.js');
      const hash = sha256 ?? createHash('sha256').update(serializeXmlFragment(root, false)).digest('hex');
      const graph = buildWordTableFragment(root, source.part, maxObjects, hash);
      this.pkg.check();
      this.objects += graph.objects.length;
      const fragment = { sourcePath: sourceXmlPath(root), currentDepth: nodePath(root).length };
      return projectTable(graph, { ...source, fragment }, page, box, locator, maxObjects, warnings, hasPageBreak(root));
    } catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
      if (error.code === 'DOCUMENT_TOO_LARGE' && error.details.unit === 'objects') this.objects += maxObjects;
      warnings.add(`PPTX_EMBEDDED_WORD_UNAVAILABLE: slide ${page} ${locator} table XML (${error.code}).`);
    }
  }

  async table(id: string, relationship: XlsxRelationship | undefined, page: number, box: PptxBox | null,
    locator: string, warnings: Set<string>): Promise<PptxTable | undefined> {
    const maxObjects = this.admit(warnings);
    if (maxObjects === undefined) return;
    const kind = relationship && pptxRelationshipKind(relationship);
    const part = kind === 'package' || kind === 'oleObject' ? this.pkg.target(relationship) : undefined;
    const size = part ? this.pkg.archive.size(part) : undefined;
    const unavailable = (reason: string) =>
      warnings.add(`PPTX_EMBEDDED_WORD_UNAVAILABLE: slide ${page} ${locator} relationship ${id} (${reason}).`);
    if (!part || !size) { unavailable('package unavailable'); return; }

    const { config } = this;
    const limit = Math.min(config.maxInputBytes, config.maxArtifactBytes, MAX_PACKAGE_BYTES);
    if (size > limit) { unavailable('package exceeds byte budget'); return; }
    if (this.bytes + size > Math.min(config.maxInputBytes, MAX_TOTAL_PACKAGE_BYTES)) {
      warnings.add('PPTX_EMBEDDED_WORD_LIMIT: embedded Word extraction reached the presentation byte budget.');
      return;
    }
    this.bytes += size;
    const limits = {
      ...config, maxInputBytes: limit, maxUncompressedBytes: Math.min(config.maxUncompressedBytes ?? Infinity, MAX_EXPANDED_BYTES),
      maxXmlBytes: Math.min(config.maxXmlBytes ?? DEFAULT_CONFIG.maxXmlBytes, MAX_PACKAGE_BYTES),
      maxArtifactBytes: Math.min(config.maxArtifactBytes, MAX_EXPANDED_BYTES),
      maxImageDimension: config.maxImageDimension ?? 8192, maxWordObjects: maxObjects,
    };
    try {
      const { buildWordGraph } = await import('./word-graph-build.js');
      const bytes = this.pkg.archive.readSync(part, limit);
      let pageBreak = false, bodySectionEnded = false;
      const graph = await buildWordGraph(bytes, { origin: 'original', limits, metafileRenderer: false,
        inspectBodyBlock(block) {
          pageBreak ||= bodySectionEnded || hasPageBreak(block);
          bodySectionEnded = isWord(block, 'sectPr');
        },
      }, this.signal);
      this.pkg.check();
      this.objects += graph.objects.length;
      return projectTable(graph, { part, relationshipId: id }, page, box, locator, limits.maxWordObjects, warnings, pageBreak);
    } catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      if (!(error instanceof DocumentError) || !isSourceFailure(error.code, error.reason)) throw error;
      if (error.code === 'DOCUMENT_TOO_LARGE' && error.details.unit === 'objects') this.objects += limits.maxWordObjects;
      unavailable(error.code);
    }
  }
}
