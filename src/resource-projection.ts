import { inlineFlow, previewLabelLines } from './office/inline-flow.js';
import { captionedMarker, pictureCaption, previewLabel } from './office/object-caption.js';
import { presentationCoverage } from './office/object-coverage.js';
import { resourceReport } from './resource-report.js';
import { packageMediaResources, presentationMediaResources } from './media-resources.js';
import { applyPresentationContentViews } from './pptx/pptx-content-views.js';
import { jsonLines } from './resource-payloads.js';
import type { DerivedArtifact } from './service-types.js';
import { takeDecodedStructure } from './decoded-structure.js';
import type {
  ResourceState, TextResource, PublishedResource, ResourceReference, ResourceAlert,
  ExtractedStructure, ExtractedTable, PreparedPicture, AlertUnit, TextUnits, UnitSpan, LineRange, RubyLineSpan,
} from './resource-types.js';
import type { WorkbookIR, TableIR, LineBlock, WorksheetReading } from './grid-types.js';
import { projectTable } from './grid.js';
import { tableHtml } from './portable-text.js';
import { extractionAccounting } from './reading-semantics.js';
import {
  foldUnitSpans, lineRange, mergeRanges, rebaseOverParts, singleUnit, type CopiedLines, type LineExtent,
} from './reading-facts.js';
import { isEbook, isPresentation, isWorkbook } from './document-formats.js';
import { displayRoute, IMAGE_RESOURCE_LEAF } from './resource-uri.js';
import {
  ebookSectionAlerts, ebookSectionLeafAlerts, ebookSectionUnit, projectEbookResources,
} from './ebook/ebook-projection.js';
import { presentationFields, workbookFields } from './office/office-field-readings.js';
import type { PptxStructure } from './pptx/pptx-types.js';
import { EBOOK_SOURCES, unpackEbook } from './ebook/ebook-packing.js';
import { ebookImageOccurrence, qualifyEbookFigures } from './ebook/ebook-figure-marks.js';
import type { EbookDocument } from './ebook/ebook-parser.js';
import { EBOOK_READING_REPRESENTATION } from './ebook/ebook-image-cache.js';
import { EMBEDDED_IMAGE_RENDERER_UNAVAILABLE } from './image/picture-resources.js';
import { materializeEbookBody } from './ebook/ebook-body-storage.js';
import { materializeEbookEvidence } from './ebook/ebook-evidence.js';
import type { EvidenceWindow } from './ebook/ebook-evidence-store.js';
import {
  alert, fail, label, linesByteLength, readingExtractionAlerts, ref, safeLines, split,
} from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';
import { projectWorkbookResources, takeWorkbookStructure } from './xlsx/workbook-resources.js';
import { workbookHiddenSummary } from './xlsx/workbook-hidden.js';
import { readWorkbookEvidence } from './xlsx/workbook-evidence.js';
import { projectSlideTableImages } from './pptx/pptx-table-reading.js';
import { SlideObjects, sourceSlideRecord, standaloneSlidePictureCounts } from './pptx/pptx-resource-identity.js';
import { inkLabel } from './office/ink.js';
import { foldInkFigures } from './pptx/pptx-ink-projection.js';
import { INLINE_PICTURE_MAPPING, placeSlidePictures } from './pptx/pptx-picture-gaps.js';
import { foldRepeatedFigures, PICTURE_REF, type FigureViewBlock } from './pptx/pptx-repeated-figures.js';
import type { EmbeddedOfficeReference } from './office/embedded-office-resources.js';
import { materializeJsonText, materializePresentationEvidence } from './pptx/presentation-evidence.js';

const tableAlert = (message: string, facts: Partial<ResourceAlert> = {}): ResourceAlert => message.startsWith('TABLE_SPAN_OVERLAP_REPAIRED') ? alert('TABLE_SPAN_OVERLAP_REPAIRED', message, 'warning', facts)
  : /^(TABLE_STRUCTURE_UNVERIFIED|TABLE_VISUAL_ONLY|TABLE_IMAGE_CELLS):/.test(message) ? alert(message.split(':')[0]!, message, 'warning', facts) : alert('TABLE_STRUCTURE', message, 'warning', facts);
const ALERT_LINE_RANGE_CAP = 64;
const TABLE_IMAGE_CODES = ['TABLE_VISUAL_ONLY', 'TABLE_IMAGE_CELLS'];
const TABLE_LAYER_CODES = ['TABLE_OVERLAY_SHAPES', 'TABLE_OVERLAP_DETECTED'];
const TABLE_STRUCTURE_LOSS = ['TABLE_SPAN_OVERLAP_REPAIRED', 'TABLE_STRUCTURE_UNVERIFIED'];
const INLINE_KNOWN_LOSS = 'Inline source objects were not fully extracted; local markers identify the affected source blocks.';
function tableReadingMarker(table: ExtractedTable, grid: ReturnType<typeof projectTable>, route: string, unverified: boolean, slide?: number) {
  const { rows, columns, shownRows, lines: body } = grid.preview;
  const dimensions = `${rows}x${columns}`;
  const imageCells = table.imageCells?.length ?? 0;
  const formulaOverlay = table.formulaOverlaySources?.length ?? 0;
  const visualOverlay = Boolean(table.visualOverlays?.length || table.overlappingTables?.length);
  const reconstructed = table.reconstruction?.method === 'positioned-overlay-grid';
  const positioned = !reconstructed && table.formulaCells;
  const shortened = shownRows < rows;
  if (table.reconstruction?.method !== 'chart-series-data' && grid.format === 'pipe' && !shortened && !unverified && !positioned && !formulaOverlay && !table.visualOnly && !imageCells && !visualOverlay && !grid.cuts && rows <= 10) {
    return { marker: `[table ${dimensions}]`, body, hasPath: false };
  }
  const attributes = [grid.preview.cases ? grid.preview.cases + ' cases' : dimensions];
  if (shortened) {
    const resume = shownRows > 0 && body.length < grid.lines.length ? `; rest at lines="${body.length + 1}-"` : '';
    attributes.push(shownRows ? `rows 1-${shownRows} of ${rows} shown${resume}` : `0 of ${rows} rows shown`);
  }
  if (unverified && !reconstructed) attributes.push('structure unverified');
  if (positioned) attributes.push(positioned + (positioned === 1 ? ' formula' : ' formulas') + ' by position');
  if (formulaOverlay && slide) attributes.push(formulaOverlay + ' positioned ' + (formulaOverlay === 1 ? 'formula outside' : 'formulas outside') + ' the grid');
  if (table.cellImageRoute === route + '/' + IMAGE_RESOURCE_LEAF) {
    attributes.push('read_image for crops');
    return { marker: `[table ${route}; ${attributes.join('; ')}]`, body, hasPath: true };
  }
  if (table.visualOnly) attributes.push('visual only');
  if (imageCells) attributes.push(`${imageCells} image cell${imageCells === 1 ? '' : 's'}`);
  return { marker: `[table ${route}; ${attributes.join('; ')}]`, body, hasPath: true };
}

function tableProjectionAlerts(
  table: ExtractedTable,
  warnings: string[],
  source: string,
  unit: AlertUnit | undefined,
): ResourceAlert[] {
  const located: Partial<ResourceAlert> = { source, ...(unit ? { unit } : {}) };
  const imageCells = table.imageCells?.length ?? 0;
  const alerts = warnings.map(message => {
    const item = tableAlert(message, located);
    return TABLE_IMAGE_CODES.includes(item.code) && imageCells ? { ...item, count: imageCells } : item;
  });
  const { formulaCells } = table;
  if (table.reconstruction?.method === 'positioned-overlay-grid') {
    alerts.push(alert('TABLE_STRUCTURE_UNVERIFIED', 'Positioned formulas and text. Cell sources are in the table data', 'warning', located));
  } else if (formulaCells) {
    alerts.push(alert('TABLE_FORMULA_CELLS_ATTACHED', `${formulaCells} empty table cell(s) were filled from positioned PPTX formulas; verify cell association against the slide image.`, 'warning', { ...located, count: formulaCells }));
  }
  const formulaOverlay = table.formulaOverlaySources?.length;
  if (formulaOverlay) {
    alerts.push(alert('TABLE_STRUCTURE_UNVERIFIED', 'Positioned formulas overlap the table and have no verified cell assignment.', 'warning', {
      ...located, count: formulaOverlay, params: { positionedFormulaOverlay: true },
    }));
  }
  if (table.visualOverlays?.some(shape => !shape.outline)) {
    alerts.push(alert('TABLE_OVERLAY_SHAPES', 'Positioned drawing shapes overlap this table. Their bounds are listed in table data.', 'warning', located));
  }
  if (table.overlappingTables?.length) {
    alerts.push(alert('TABLE_OVERLAP_DETECTED', 'This table overlaps another table on the slide. Its relative layer order is listed in table data.', 'warning', located));
  }
  return alerts;
}

function inlineLossLines(blocks: readonly LineBlock[]): LineRange[] | undefined {
  const lossy = blocks.filter(block => block.knownLoss);
  const lines = mergeRanges(lossy.map(block => lineRange(block.startLine, block.endLine)));
  return lines.length && lines.length <= ALERT_LINE_RANGE_CAP ? lines : undefined;
}

function isInlineLoss(item: ResourceAlert): boolean {
  return item.code === 'KNOWN_LOSS' && item.params?.condition === 'inline';
}

function slideInlineLoss(item: ResourceAlert, blocks: readonly LineBlock[], unit: AlertUnit): ResourceAlert[] {
  if (!blocks.some(block => block.knownLoss)) {
    return [];
  }
  const { lines: _deckLines, ...fact } = item;
  const lines = inlineLossLines(blocks);
  return [{ ...fact, unit, ...(lines ? { lines } : {}) }];
}

function slideLeafAlerts(
  deckAlerts: readonly ResourceAlert[],
  copied: readonly CopiedLines[],
  blocks: readonly LineBlock[],
  unit: AlertUnit,
): ResourceAlert[] {
  const result: ResourceAlert[] = [];
  for (const item of deckAlerts) {
    if (item.unit?.kind === 'slide' && item.unit.index !== unit.index) {
      continue;
    }
    if (isInlineLoss(item) && !item.lines) {
      result.push(...slideInlineLoss(item, blocks, unit));
    } else if (!item.lines) {
      result.push(item);
    } else {
      const lines = rebaseOverParts(item.lines, copied);
      if (lines.length) {
        result.push({ ...item, lines, ...(isInlineLoss(item) ? { unit } : {}) });
      }
    }
  }
  return result;
}

function sourceSlideCount(alerts: readonly ResourceAlert[], recorded: number): number {
  const listed = alerts.find(item => item.code === 'PRESENTATION_SLIDES_TRUNCATED')?.params?.sourceSlides;
  return typeof listed === 'number' && listed > recorded ? listed : recorded;
}
function distinctReferences(references: ResourceReference[]): ResourceReference[] {
  const result: ResourceReference[] = [];
  const positions = new Map<string, number>();
  for (const reference of references) {
    const position = reference.status === 'available' ? positions.get(reference.uri) : undefined;
    if (position === undefined) {
      if (reference.status === 'available') positions.set(reference.uri, result.length);
      result.push(reference);
    } else {
      const lines = [...(result[position]?.lines ?? []), ...(reference.lines ?? [])];
      result[position] = { ...reference, ...(lines.length ? { lines: mergeRanges(lines) } : {}) };
    }
  }
  return result;
}

const GENERIC_EMBEDDED_TITLE = /^(?:object|picture|image|graphic|shape|embedded(?:\s+\w+)?)\s*\d*$/iu;

function cleanEmbeddedTitle(value: string | undefined): string | undefined {
  const trimmed = value?.replace(/[\r\n\t]+/gu, ' ').trim();
  if (!trimmed || GENERIC_EMBEDDED_TITLE.test(trimmed)) return undefined;
  return trimmed.length > 60 ? `${trimmed.slice(0, 59)}…` : trimmed;
}

function embeddedMetaDetails(
  doc: EmbeddedOfficeReference,
  previewRoute: string | undefined,
  previewUnavailable: boolean,
  previewTitle?: string,
): string[] {
  const parts: string[] = [];
  const decodedUri = (() => {
    try { return decodeURIComponent(doc.uri).toLowerCase(); } catch { return doc.uri.toLowerCase(); }
  })();
  if (doc.originalFilename && !decodedUri.includes(`/embedded/${doc.originalFilename.toLowerCase()}`)) {
    parts.push(`name=${JSON.stringify(doc.originalFilename)}`);
  } else {
    const title = cleanEmbeddedTitle(doc.documentTitle ?? previewTitle);
    if (title && !decodedUri.includes(`/embedded/${title.toLowerCase()}`)) {
      parts.push(`title=${JSON.stringify(title)}`);
    }
  }
  if (doc.sheetNames?.length) {
    const shown = doc.sheetNames.slice(0, 4).map(name => JSON.stringify(name)).join(', ');
    const more = doc.sheetNames.length > 4 ? ` (+${doc.sheetNames.length - 4} more)` : '';
    parts.push(`sheets: ${shown}${more}`);
  }
  if (previewRoute) {
    parts.push(`preview ${displayRoute(previewRoute, 'read_image')}`);
  } else if (previewUnavailable) {
    parts.push('preview unavailable');
  }
  return parts;
}

function formatEmbeddedMarker(
  type: string,
  uriText: string,
  details: readonly string[],
  previewRoute: string | undefined,
  maxLineChars: number,
): { line: string; uriInline: boolean; previewInline: boolean } {
  const full = details.length ? `[embedded ${type} ${uriText}; ${details.join('; ')}]` : `[embedded ${type} ${uriText}]`;
  if (full.length <= maxLineChars) {
    return { line: full, uriInline: true, previewInline: Boolean(previewRoute) };
  }
  if (previewRoute) {
    const withPreview = `[embedded ${type} ${uriText}; preview ${displayRoute(previewRoute, 'read_image')}]`;
    if (withPreview.length <= maxLineChars) {
      return { line: withPreview, uriInline: true, previewInline: true };
    }
  }
  const bare = `[embedded ${type} ${uriText}]`;
  if (bare.length <= maxLineChars) {
    return { line: bare, uriInline: true, previewInline: false };
  }
  return { line: `[embedded ${type}]`, uriInline: false, previewInline: false };
}

interface EmbeddedPreviewMeta {
  previewRoute?: string;
  previewUnavailable?: boolean;
  previewTitle?: string;
}

interface PairedEmbeddedPreview {
  pictureIndex: number;
  base: string;
  slide?: number;
  title?: string;
}

export interface LineReplacement {
  inlineText?: LineBlock;
  availableFigure?: true;
  previewLabelOffset?: number;
  end: number;
  lines: string[];
  markerOffset: number;
  tableFormat?: TextResource['tableFormat'];
  tableWindow?: TextResource['tableWindow'];
}

interface BoundReference {
  reference: ResourceReference;
  sourceLine: number;
  offset: number;
}

type PublishedFigure = { id: number; imageRoute: string | undefined; metaRoute: string; reason: string | undefined };
type PublishFigureFn = (pictureIndex: number, base: string, slide?: number, tableDirectory?: string, alternate?: boolean) => PublishedFigure;
type EvidenceTextFn = (raw: unknown) => Pick<TextResource, 'lines' | 'jsonText'>;

function publishEmbeddedInventory(
  embedded: readonly EmbeddedOfficeReference[],
  embeddedPreviewMeta: ReadonlyMap<string, EmbeddedPreviewMeta>,
  format: string,
  slidePage: number | undefined,
  uri: (route: string) => string,
  resources: [string, PublishedResource][],
  references: ResourceReference[],
) {
  if (!embedded.length) return;
  const directory = slidePage === undefined ? 'embedded' : `slides/${slidePage}/embedded`;
  const facts = embedded.map(({ file: _file, ...source }) => {
    const meta = embeddedPreviewMeta.get(source.sourceId);
    return { ...source, ...(meta?.previewRoute ? { previewRoute: meta.previewRoute } : {}) };
  });
  resources.push([directory + '/index.txt', { type: 'text',
    lines: embedded.map(item => {
      const meta = embeddedPreviewMeta.get(item.sourceId);
      const details = embeddedMetaDetails(item, meta?.previewRoute, Boolean(meta?.previewUnavailable), meta?.previewTitle);
      const suffix = details.length ? ` (${details.join('; ')})` : '';
      const unitLabel = isWorkbook(format) ? `Sheet ${item.page}` : `Slide ${item.page}`;
      return `${unitLabel} object ${item.ordinal} (${item.format.toUpperCase()}) ${item.uri}${suffix}`;
    }),
    itemCount: embedded.length, selection: 'embedded Office documents', representation: 'embedded-office-index',
    references: [...embedded.map((item, index) => ({ ...ref(item.uri, `${item.format.toUpperCase()} document`, 'text'), lines: [lineRange(index + 1)] }))],
    alerts: [], processedUnits: 1, totalUnits: 1 }]);
  references.push({ ...ref(uri(directory + '/index.txt'), 'Embedded Office documents', 'data'),
    ...(slidePage === undefined ? { scope: 'document' } : { lines: [lineRange(1)] }) });
  return facts;
}

function pairEmbeddedPreviews(
  entries: readonly FigureViewBlock[],
  raw: ExtractedStructure,
  embeddedById: ReadonlyMap<string, EmbeddedOfficeReference>,
): { pairedPreviewByEmbedded: Map<string, PairedEmbeddedPreview>; absorbedPreviewLines: Set<number> } {
  const pairedPreviewByEmbedded = new Map<string, PairedEmbeddedPreview>();
  const absorbedPreviewLines = new Set<number>();
  const embeddedBySourceKey = new Map<string, EmbeddedOfficeReference>();
  for (const entry of entries) {
    const textMatch = /^#\/texts\/(\d+)$/.exec(entry.blockId ?? '');
    const doc = textMatch ? embeddedById.get(raw.texts?.[Number(textMatch[1])]?.sourceObject ?? '') : undefined;
    if (!doc) continue;
    const slide = entry.locations?.[0]?.page ?? doc.page;
    const key = `${slide}\0${doc.sourceObject}`;
    if (!embeddedBySourceKey.has(key)) embeddedBySourceKey.set(key, doc);
  }
  for (const entry of entries) {
    if (entry.repeatedFigures || entry.label !== 'picture') continue;
    const pictureMatch = PICTURE_REF.exec(entry.blockId ?? '');
    if (!pictureMatch) continue;
    const pictureIndex = Number(pictureMatch[1]);
    const picture = raw.pictures?.[pictureIndex];
    const slide = entry.locations?.[0]?.page;
    if (!picture?.sourceObject || slide === undefined) continue;
    const doc = embeddedBySourceKey.get(`${slide}\0${picture.sourceObject}`);
    if (!doc || pairedPreviewByEmbedded.has(doc.sourceId)) continue;
    pairedPreviewByEmbedded.set(doc.sourceId, {
      pictureIndex,
      base: `slides/${slide}`,
      slide,
      title: picture.title ?? picture.description,
    });
    absorbedPreviewLines.add(entry.startLine);
  }
  return { pairedPreviewByEmbedded, absorbedPreviewLines };
}

function projectTableEntry(params: {
  entry: FigureViewBlock;
  tableMatch: RegExpExecArray;
  base: string;
  slide: number | undefined;
  raw: ExtractedStructure;
  book: EbookDocument | undefined;
  presentation: boolean;
  format: string;
  maxLineChars: number;
  maxArtifactBytes: number;
  slideObjects: SlideObjects | undefined;
  evidenceText: EvidenceTextFn;
  uri: (route: string) => string;
  publishFigure: PublishFigureFn;
  resources: [string, PublishedResource][];
  alerts: ResourceAlert[];
  tableAlertsBySourceLine: Map<number, ResourceAlert[]>;
  replacement: Map<number, LineReplacement>;
  bind: (reference: ResourceReference, sourceLine: number) => void;
}): void {
  const {
    entry, tableMatch, base, slide, raw, book, presentation, format, maxLineChars, maxArtifactBytes,
    slideObjects, evidenceText, uri, publishFigure, resources, alerts, tableAlertsBySourceLine, replacement, bind,
  } = params;
  const source = raw.tables?.[Number(tableMatch[1])];
  if (!source) return;
  const table = slideObjects?.table(source) ?? source;
  const fallbackId = Number(tableMatch[1]) + 1;
  const id = String(slideObjects?.ordinal(tableMatch[0], fallbackId) ?? fallbackId);
  const formulaPreviews = slideObjects && source.formulaPreviews?.flatMap(({ row, column, picture }) => {
    const match = PICTURE_REF.exec(picture);
    if (!match) return [];
    const { imageRoute, metaRoute, reason } = publishFigure(Number(match[1]), base, slide);
    return [{ row, column, picture: slideObjects.id(picture), resource: imageRoute ?? metaRoute, ...(reason && { limitation: reason }) }];
  });
  const directory = `${base ? base + '/' : ''}tables/${id}`;
  const cellImages = slide && presentation && table.imageCells?.length ? projectSlideTableImages(
    source, table, directory, uri, (index, tableDirectory) => publishFigure(index, base, slide, tableDirectory),
  ) : undefined;
  const route = `${directory}/reading.txt`, dataRoute = `meta/${directory}/record.json`;
  if (slide && isPresentation(format) && table.cellImageRoute !== directory + '/' + IMAGE_RESOURCE_LEAF) {
    const image = slideObjects?.imageForTable(table, slide);
    const alternate = source.alternatePicture && PICTURE_REF.exec(source.alternatePicture);
    const saved = alternate && image?.slideRegion && !image.slideRegion.overlay
      ? publishFigure(Number(alternate[1]), base, slide, directory, true) : undefined;
    if (image && !saved?.imageRoute) resources.push([directory + '/image.png', image]);
  }
  const grid = projectTable(table, { maxCellCharacters: maxLineChars, tableId: id, maxViewBytes: maxArtifactBytes,
    maxLineChars,
    cellPath: () => dataRoute });
  const nestedTableData: TableIR[] = [];
  if (isEbook(format)) {
    const visited = new Set<string>(), pending = [table];
    while (pending.length) for (const child of (pending.pop()! as TableIR & { nestedTables?: { self_ref: string }[] }).nestedTables ?? []) {
      if (visited.has(child.self_ref)) continue; visited.add(child.self_ref);
      const found = raw.tables?.find(value => value.self_ref === child.self_ref);
      if (found) { nestedTableData.push(found); pending.push(found); }
    }
  }
  const tableEvidence = nestedTableData.length || formulaPreviews?.length ? {
    ...table, ...(nestedTableData.length && { nestedTableData }), ...(formulaPreviews?.length && { formulaPreviews }),
  } : table;
  const tableDataView = { ...(formulaPreviews?.length && { formulaPreviews }), ...tableEvidence, projection: grid.coverage };
  const ownerUnit: AlertUnit | undefined = isPresentation(format) && slide ? { kind: 'slide', index: slide }
    : isEbook(format) ? ebookSectionUnit(raw as unknown as EbookDocument, entry.locations?.[0]?.section) : undefined;
  const tableAlerts = tableProjectionAlerts(table, grid.warnings ?? [], table.self_ref || tableMatch[0], ownerUnit)
    .filter(item => !cellImages?.allLinked || !TABLE_IMAGE_CODES.includes(item.code));
  const rootTableAlerts = tableAlerts.filter(item => item.code !== 'TABLE_STRUCTURE').map(item => ({ ...item }));
  alerts.push(...rootTableAlerts);
  if (isPresentation(format)) tableAlertsBySourceLine.set(entry.startLine, rootTableAlerts);
  const tableLoss = tableAlerts.some(item => TABLE_STRUCTURE_LOSS.includes(item.code) && !item.params?.positionedFormulaOverlay);
  const childLines: string[] = [];
  const cellReferences = cellImages?.rows(grid.tableRows);
  const tableReferences: ResourceReference[] = cellReferences ? distinctReferences([...cellReferences.values()].flat()) : [];
  if (isEbook(format)) {
    const nested = (table as import('./ebook/ebook-parser.js').EbookTable).nestedTables;
    const positions = new Map<string, number>();
    if (nested?.length) for (const [row, line] of grid.lines.entries()) {
      for (const match of line.matchAll(/(?<!\\)\[table (tables\/\d+)\]/gu)) positions.set(match[1]!, row);
    }
    for (const child of nested ?? []) {
      const match = /^#\/tables\/(\d+)$/u.exec(child.self_ref);
      if (!match) continue;
      const childId = Number(match[1]) + 1;
      const nestedRoute = `${base ? base + '/' : ''}tables/${childId}`;
      const reference = ref(uri(nestedRoute), `Nested table ${childId}`, 'grid');
      const row = positions.get(nestedRoute) ?? -1;
      if (row < 0) childLines.push(`[table ${nestedRoute} · r${child.row + 1}c${child.column + 1}]`);
      reference.lines = [lineRange(row < 0 ? grid.lines.length + childLines.length : row + 1)];
      tableReferences.push(reference);
    }
  }
  if (presentation && (table.visualOverlays?.length || table.overlappingTables?.length)) {
    tableReferences.push({ ...ref(uri(dataRoute), 'Table overlay source evidence', 'data'), inline: false });
  }
  const previews = (formulaPreviews ?? []).flatMap((preview): ResourceReference[] => {
    const previewLabel = `Formula preview r${preview.row + 1}c${preview.column + 1}`;
    const evidence = { inline: false, role: 'evidence' as const };
    return preview.limitation ? [
      { label: previewLabel, kind: 'image', uri: null, status: 'unavailable', reason: preview.limitation, ...evidence },
      { ...ref(uri(preview.resource), previewLabel + ' provenance', 'data'), ...evidence },
    ] : [{ ...ref(uri(preview.resource), previewLabel, 'image'), ...evidence }];
  });
  const previewIndex = previews.length ? ref(uri(dataRoute), 'Saved formula previews by cell', 'data') : undefined;
  if (previewIndex) {
    tableReferences.push({ ...previewIndex, inline: false, lines: [lineRange(1, grid.lines.length)] });
    tableReferences.push(...previews);
  }
  let gridAlerts = tableAlerts.map(item => TABLE_LAYER_CODES.includes(item.code) && grid.lines.length
    ? { ...item, lines: [lineRange(1, grid.lines.length)] } : item);
  if (table.reconstruction?.method === 'positioned-overlay-grid') {
    const gridLines = [lineRange(1, grid.lines.length)];
    tableReferences.push({ ...ref(uri(dataRoute), 'Table row and cell source evidence', 'data'), inline: false, lines: gridLines });
    gridAlerts = gridAlerts.map(item => item.code === 'TABLE_STRUCTURE_UNVERIFIED' ? { ...item, lines: gridLines } : item);
  }
  if (table.formulaOverlaySources?.length && slide) {
    const gridLines = [lineRange(1, grid.lines.length)];
    tableReferences.push({ ...ref(uri(base + '/reading.txt'), 'Slide text with positioned formulas'), inline: false, lines: gridLines });
    gridAlerts = gridAlerts.map(item => item.params?.positionedFormulaOverlay ? { ...item, lines: gridLines } : item);
  }
  resources.push([route, { type: 'text', lines: [...grid.lines, ...childLines], blocks: grid.index.blocks, tableFormat: grid.format, tableWindow: grid.tableWindow, selection: `table ${id}`, representation: 'table-cell-records', raw: tableEvidence, references: tableReferences, alerts: gridAlerts, processedUnits: 1, totalUnits: 1 }]);
  const evidence = book ? { lines: [] } : evidenceText(tableDataView);
  resources.push([dataRoute, { type: 'text', ...evidence, selection: `table ${id} data`, representation: 'table-ir', raw: tableDataView, references: previews, alerts: [], processedUnits: 1, totalUnits: 1 }]);
  const html = tableHtml(table, raw.tables);
  resources.push([`meta/${directory}/table.html`, { type: 'text', lines: split(html), selection: `table ${id} HTML`, representation: 'table-html', raw: tableEvidence,
    references: previewIndex ? [{ ...previewIndex, inline: false, role: 'evidence' }, ...previews] : [], alerts: [], processedUnits: 1, totalUnits: 1 }]);
  const preview = tableReadingMarker(table, grid, directory, tableLoss, slide);
  const { body, hasPath } = preview;
  const caption = grid.preview.chartCaption;
  const combined = caption && body[0] === caption && grid.preview.shownRows === grid.preview.rows && !tableLoss && !table.formulaCells && !table.formulaOverlaySources?.length
    ? caption.slice(0, -1) + '; ' + directory + ']' : undefined;
  const sameAddress = table.cellImageRoute === directory + '/' + IMAGE_RESOURCE_LEAF;
  const combineSource = sameAddress && preview.marker.length <= maxLineChars && grid.tableRows[0]?.row === 0
    && grid.tableRows[1]?.row !== 0;
  const inline = combineSource || !!combined && combined.length <= maxLineChars;
  const marker = inline && combined ? combined : preview.marker;
  const compact = presentation && marker.length > maxLineChars;
  const { rows, columns } = grid.preview;
  const generated: LineReplacement = {
    end: entry.endLine, lines: [compact ? `[table ${id}; ${rows}x${columns}]` : marker],
    markerOffset: 0, tableFormat: grid.format,
    tableWindow: inline ? { ...grid.tableWindow, firstRowLine: grid.tableWindow.firstRowLine - 1,
      lastRowLine: grid.tableWindow.lastRowLine - 1 } : grid.tableWindow,
  };
  replacement.set(entry.startLine, generated);
  const tableReference = ref(uri(route), `Table ${id} full grid`, 'grid');
  if (compact) bind({ ...tableReference, inline: false }, entry.startLine);
  else if (hasPath) bind(tableReference, entry.startLine);
  else bind({ ...tableReference, inline: false, role: 'evidence' }, entry.startLine);
  for (const preview of previews) bind({ ...preview }, entry.startLine);
  for (let i = 0; i < body.length; i++) {
    if (i || !inline) generated.lines.push(body[i]!);
    for (const reference of cellReferences?.get(i + 1) ?? []) bind({ ...reference }, entry.startLine);
  }
}

function rebuildProjectedLines(params: {
  original: readonly string[];
  entries: readonly FigureViewBlock[];
  replacement: ReadonlyMap<number, LineReplacement>;
  sourceRubyLines: Record<number, RubyLineSpan[]> | undefined;
  presentation: boolean;
  maxLineChars: number;
  slideObjects: SlideObjects | undefined;
  tableAlertsBySourceLine: ReadonlyMap<number, ResourceAlert[]>;
  bound: readonly BoundReference[];
  references: ResourceReference[];
  atomicLines: Set<number>;
  tableAlertExtents: { facts: ResourceAlert[]; extent: LineExtent }[];
}): { lines: string[]; blocks: LineBlock[]; rubyLines: Record<number, RubyLineSpan[]> | undefined } {
  const {
    original, entries, replacement, sourceRubyLines, presentation, maxLineChars,
    slideObjects, tableAlertsBySourceLine, bound, references, atomicLines, tableAlertExtents,
  } = params;
  const lines: string[] = [];
  let blocks: LineBlock[] = [];
  let rubyLines: Record<number, RubyLineSpan[]> | undefined;
  const generatedStart = new Map<number, number>();
  let sourceIndex = 0;
  for (let i = 1; i <= original.length; i++) {
    while (sourceIndex < entries.length && entries[sourceIndex]!.endLine < i) sourceIndex++;
    const sourceBlock = (entries[sourceIndex]?.startLine ?? Infinity) <= i ? entries[sourceIndex] : null;
    const replacementBlock = replacement.get(i);
    const start = lines.length + 1;
    if (replacementBlock) {
      if (replacementBlock.lines.length === 0) {
        i = replacementBlock.end;
        continue;
      }
      generatedStart.set(i, start);
      if (!presentation || replacementBlock.lines[replacementBlock.markerOffset]!.length <= maxLineChars) {
        atomicLines.add(start + replacementBlock.markerOffset);
      }
      for (const line of replacementBlock.lines) lines.push(line);
      const tableFacts = tableAlertsBySourceLine.get(i);
      if (tableFacts?.length) {
        tableAlertExtents.push({ facts: tableFacts, extent: { startLine: start, endLine: lines.length } });
      }
      i = replacementBlock.end;
    } else {
      lines.push(original[i - 1]!);
      const spans = sourceRubyLines?.[i];
      if (spans?.length) {
        rubyLines ??= {};
        rubyLines[start] = spans;
      }
    }
    const previous = blocks.at(-1);
    if (previous?._sourceIndex === sourceIndex && previous.endLine === start - 1) previous.endLine = lines.length;
    else blocks.push({ _sourceIndex: sourceIndex, blockId: sourceBlock?.blockId ?? 'unmapped',
      ...(sourceBlock?.mergedBlockIds?.length ? { mergedBlockIds: sourceBlock.mergedBlockIds } : {}),
      ...(sourceBlock?.prose && { prose: sourceBlock.prose }),
      ...(sourceBlock?.slideDiagram && { slideDiagram: sourceBlock.slideDiagram }),
      ...(replacementBlock?.previewLabelOffset && { previewLabelOffset: replacementBlock.previewLabelOffset }),
      ...(sourceBlock?.slideDetail && { slideDetail: sourceBlock.slideDetail }),
      ...(sourceBlock?.alignedColumns && { alignedColumns: sourceBlock.alignedColumns }),
      locations: sourceBlock?.locations ?? [],
      ...(replacementBlock?.inlineText && {
        mergedBlockIds: [replacementBlock.inlineText.blockId!],
        locations: [...replacementBlock.inlineText.locations ?? [], ...sourceBlock?.locations ?? []],
      }),
      ...(sourceBlock?.generated ? { generated: true } : {}),
      ...(sourceBlock?.marker ? { marker: sourceBlock.marker } : {}),
      ...(sourceBlock?.contentLayer ? { contentLayer: sourceBlock.contentLayer } : {}),
      ...(sourceBlock?.sourceFurniture ? { sourceFurniture: sourceBlock.sourceFurniture } : {}),
      ...(sourceBlock?.knownLoss ? { knownLoss: true } : {}),
      ...(sourceBlock?.previewText && { previewText: true }),
      ...(sourceBlock?.visualDetail && { visualDetail: true }),
      ...(replacementBlock?.tableWindow && { tableWindow: replacementBlock.tableWindow }),
      startLine: start, endLine: lines.length, label: sourceBlock?.label ?? 'document block', mapping: replacementBlock?.tableFormat ? `source-table-${replacementBlock.tableFormat}`
          : replacementBlock?.inlineText ? INLINE_PICTURE_MAPPING : sourceBlock?.repeatedFigures ? sourceBlock.mapping : sourceBlock ? 'source-block' : 'unavailable' });
  }
  blocks = blocks.map(({ _sourceIndex, ...entry }) => {
    if (slideObjects && entry.blockId) entry.blockId = slideObjects.id(entry.blockId);
    if (slideObjects && entry.mergedBlockIds) entry.mergedBlockIds = entry.mergedBlockIds.map(id => slideObjects.id(id));
    return entry;
  });
  const emitted = new Set<ResourceReference>();
  for (const item of bound) {
    const start = generatedStart.get(item.sourceLine);
    if (start === undefined) continue;
    item.reference.lines = [lineRange(start + item.offset)];
    emitted.add(item.reference);
  }
  const generatedReferences = new Set(bound.map(item => item.reference));
  for (let index = references.length - 1; index >= 0; index--) {
    if (generatedReferences.has(references[index]!) && !emitted.has(references[index]!)) references.splice(index, 1);
  }
  return { lines, blocks, rubyLines };
}

function finalizeEbookProjection(
  book: EbookDocument,
  raw: ExtractedStructure,
  view: TextResource,
  metadata: DerivedArtifact['metadata'],
  pictureResources: PreparedPicture[],
  readMaxLineLength: number,
  uri: (route: string) => string,
  resources: [string, PublishedResource][],
  alerts: ResourceAlert[],
): void {
  view.representation = EBOOK_READING_REPRESENTATION;
  view.coverage = { ...view.coverage, ...metadata.coverage };
  view.semanticQuality = metadata.coverage?.semanticQuality === 'known-loss' ? 'known-loss' : 'not-verified';
  resources.push(...projectEbookResources(book, view, pictureResources, uri, resources, metadata.format));
  for (const [route, resource] of resources) {
    if (resource.type !== 'text' || /^sections\/\d+\/reading\.txt$/.test(route)) continue;
    resource.lines = safeLines(resource.lines, readMaxLineLength, resource.blocks ?? [], {
      extents: resource.units?.spans, located: resource.references,
    }).lines;
  }
  if (view.sourceAccounting) {
    const quality = view.semanticQuality === 'known-loss' || view.sourceAccounting.semanticQuality === 'known-loss' ? 'known-loss' : 'not-verified';
    view.semanticQuality = quality; view.sourceAccounting.semanticQuality = quality;
    view.sourceAccounting.savedPreviewAvailableCount = pictureResources.filter(picture => picture.evidenceKind === 'embedded-asset'
      && ebookImageOccurrence(book.pictures[picture.pictureIndex]!)).length;
    const distinctKeys = new Set<string>();
    for (const [index, picture] of book.pictures.entries()) {
      if (!ebookImageOccurrence(picture)) continue;
      const asset = picture.asset as { sourceSha256?: string } | undefined;
      distinctKeys.add(asset?.sourceSha256 ? `sha256:${asset.sourceSha256}` : `occurrence:${index}`);
    }
    const tableImages = (raw.tables ?? []).reduce((count, table) => count + (table.imageCells?.length ?? 0), 0);
    const uniqueCount = distinctKeys.size + tableImages;
    if (uniqueCount > 0 && uniqueCount < (view.sourceAccounting.visualOnlyObjectCount ?? 0)) {
      view.sourceAccounting.uniqueVisualObjectCount = uniqueCount;
    }
  }
  const parserAlerts = [...alerts];
  const leafAlerts = ebookSectionLeafAlerts(book, parserAlerts);
  for (const [route, resource] of resources) {
    const section = /^sections\/([1-9]\d*)\/reading\.txt$/.exec(route);
    if (section && resource.type === 'text') resource.alerts = leafAlerts(Number(section[1]), resource.lines.length);
  }
  alerts.splice(0, alerts.length, ...ebookSectionAlerts(book, parserAlerts, view.blocks ?? []));
}

function finalizePresentationProjection(
  raw: ExtractedStructure,
  view: TextResource,
  format: string,
  config: DocumentResources['config'],
  slidePage: number | undefined,
  uri: (route: string) => string,
  resources: [string, PublishedResource][],
): void {
  const slides = raw as unknown as PptxStructure;
  for (const entry of presentationFields(slides, config, slidePage)) resources.push(entry);
  if (isPresentation(format)) {
    const media = presentationMediaResources(slides, uri, { lineWidth: config.readMaxLineLength, maxViewBytes: config.maxArtifactBytes }, slidePage);
    for (const entry of media) resources.push(entry);
    if (media.length && slidePage === undefined) {
      const path = 'media/index.txt';
      view.references.push({ ...ref(uri(path), 'Embedded audio and video'), inline: false, role: 'navigation' });
    }
  }
  if (slidePage !== undefined) return;
  const notesBySlide = new Map<number, string[]>();
  for (const block of view.blocks ?? []) {
    if (block.contentLayer !== 'notes') continue;
    const slideNo = block.locations?.[0]?.page;
    if (slideNo === undefined) continue;
    const list = notesBySlide.get(slideNo) ?? [];
    for (let lineNo = block.startLine; lineNo <= block.endLine; lineNo++) {
      list.push((view.lines[lineNo - 1] ?? '').replace(/^\[notes\]\s*/u, ''));
    }
    notesBySlide.set(slideNo, list);
  }
  if (raw.sections?.length && view.units?.spans?.length) {
    const spanBySlide = new Map(view.units.spans.map(span => [span.unit, span]));
    const landmarks: { line: number; label: string }[] = [];
    for (const section of raw.sections) {
      if (!section.slides.length) continue;
      const firstSlide = section.slides[0]!;
      const lastSlide = section.slides.at(-1)!;
      const firstSpan = spanBySlide.get(firstSlide);
      if (!firstSpan) continue;
      const rangeLabel = firstSlide === lastSlide ? `slide ${firstSlide}` : `slides ${firstSlide}-${lastSlide}`;
      landmarks.push({ line: firstSpan.startLine, label: `Section: ${section.name} (${rangeLabel})` });
    }
    if (landmarks.length) {
      view.outlineLandmarks = [...(view.outlineLandmarks ?? []), ...landmarks].sort((a, b) => a.line - b.line);
    }
  }
  for (const [slideNo, noteLines] of notesBySlide) {
    resources.push([`slides/${slideNo}/notes.txt`, {
      type: 'text',
      lines: noteLines,
      selection: `slide ${slideNo} speaker notes`,
      representation: 'slide-notes',
      references: [],
      alerts: [],
      processedUnits: 1,
      totalUnits: 1,
    }]);
  }
  applyPresentationContentViews(raw, view, resources);
  if (raw.sections?.length && view.units?.spans?.length) {
    const spanBySlide = new Map(view.units.spans.map(span => [span.unit, span]));
    const landmarks: { line: number; label: string }[] = [];
    for (const section of raw.sections) {
      const visibleSlides = section.slides.filter(n => spanBySlide.has(n));
      if (!visibleSlides.length) continue;
      const firstSpan = spanBySlide.get(visibleSlides[0]!)!;
      const rangeLabel = section.slides[0] === section.slides.at(-1)
        ? `slide ${section.slides[0]}`
        : `slides ${section.slides[0]}-${section.slides.at(-1)}`;
      landmarks.push({ line: firstSpan.startLine, label: `Section: ${section.name} (${rangeLabel})` });
    }
    view.outlineLandmarks = landmarks.length ? landmarks.sort((a, b) => a.line - b.line) : undefined;
  }
}

export function projectReading(owner: Pick<DocumentResources, 'config' | 'registry'>, state: ResourceState, parsed: DerivedArtifact,
  pictureResources: PreparedPicture[] = [], prefix = '', slidePage?: number, embedded: EmbeddedOfficeReference[] = []) {
  const raw = (isWorkbook(state.format) ? takeWorkbookStructure(parsed)
    : takeDecodedStructure(parsed.artifacts['document.json']!)) as ExtractedStructure;
  const book = isEbook(state.format) ? raw as unknown as EbookDocument : undefined;
  const metadata = parsed.metadata;
  const presentation = isPresentation(state.format);
  const evidenceText: EvidenceTextFn = value =>
    presentation ? { lines: [], jsonText: true } : { lines: Array.from(jsonLines(value)) };
  const slideObjects = presentation ? new SlideObjects(raw) : undefined;
  const maxLineChars = owner.config.readMaxLineLength;
  const references: ResourceReference[] = [];
  const alerts = readingExtractionAlerts(metadata);
  const resources: [string, PublishedResource][] = [];
  const rootUri = owner.registry.uri(state.mount, '');
  const uri = (route: string) => {
    const full = prefix + route;
    if (!full) return rootUri;
    if (/^[a-z0-9/_.-]+$/i.test(full) && !full.startsWith('/') && !full.includes('//')) return `${rootUri}/${full}`;
    return owner.registry.uri(state.mount, full);
  };
  const embeddedById = new Map(embedded.map(item => [item.sourceId, item]));
  const embeddedPreviewMeta = new Map<string, EmbeddedPreviewMeta>();
  const compatibilityAudit = parsed.artifacts['compatibility-audit.json']
    ? JSON.parse(parsed.artifacts['compatibility-audit.json'].toString('utf8'))
    : undefined;
  let lines: string[], blocks: LineBlock[], workbookCoverage: Record<string, unknown> | undefined;
  let workbookSheetFacts: WorksheetReading[] | undefined;
  let workbookUnreadSheets: string[] | undefined;
  let rubyLines: Record<number, RubyLineSpan[]> | undefined;
  let inlineLoss: ResourceAlert | undefined;
  let sheetSpans: UnitSpan[] = [];
  const tableAlertExtents: { facts: ResourceAlert[]; extent: LineExtent }[] = [];
  const atomicLines = new Set<number>();
  let units: TextUnits | undefined;
  if (isWorkbook(state.format)) {
    const workbook = projectWorkbookResources(owner.config, state, raw as WorkbookIR, prefix, alerts, embeddedById);
    ({ lines, blocks, coverage: workbookCoverage, sheets: workbookSheetFacts, unreadSheets: workbookUnreadSheets, sheetSpans } = workbook);
    references.push(...workbook.references);
    if (!prefix) resources.push(...workbookFields(raw as WorkbookIR, owner.config));
  } else {
    const original = takeDecodedStructure(parsed.artifacts['view.txt']!, data => split(data.toString('utf8'))) as string[];
    const index = takeDecodedStructure(parsed.artifacts['line-index.json']!) as {
      blocks?: LineBlock[]; layout?: unknown; rubyLines?: Record<number, RubyLineSpan[]>;
    };
    if (book && 'codec' in index) {
      unpackEbook(book, index, original, parsed.artifacts[EBOOK_SOURCES]!, owner.config);
    }
    workbookCoverage = { layout: index.layout };
    const preparedByIndex = new Map(pictureResources.map(item => [item.pictureIndex, item]));
    if (book) qualifyEbookFigures(book, original, index, preparedByIndex);
    const figures: FigureViewBlock[] = presentation && slidePage === undefined && !metadata.selectedSlides
      ? foldRepeatedFigures(index.blocks ?? [], raw, preparedByIndex, sourceSlideCount(alerts, metadata.pageCount ?? 0), maxLineChars)
      : index.blocks ?? [];
    const entries = presentation ? foldInkFigures(figures, raw, preparedByIndex) : figures;
    if (entries.some(entry => entry.knownLoss)) {
      inlineLoss = alert('KNOWN_LOSS', INLINE_KNOWN_LOSS, 'warning', { params: { condition: 'inline' } });
      alerts.unshift(inlineLoss);
    }
    const replacement = new Map<number, LineReplacement>();
    const tableAlertsBySourceLine = new Map<number, ResourceAlert[]>();
    const savedEquations = new Set<number>();
    const publishFigure: PublishFigureFn = (pictureIndex, base, slide, tableDirectory, alternate) => {
      const key = '#/pictures/' + pictureIndex, fallbackId = pictureIndex + 1;
      const id = slideObjects?.ordinal(key, fallbackId) ?? fallbackId;
      const picture = raw.pictures?.[pictureIndex], prepared = preparedByIndex.get(pictureIndex);
      if (picture?.equationPreview) savedEquations.add(pictureIndex);
      const mimeType = prepared?.mimeType ?? 'image/png';
      const directory = (base ? base + '/' : '') + 'figures/' + id;
      const imageRoute = prepared?.evidenceKind === 'embedded-asset' ? `${tableDirectory ?? directory}/${IMAGE_RESOURCE_LEAF}` : undefined;
      if (imageRoute && prepared?.evidenceKind === 'embedded-asset') {
        resources.push([imageRoute, { type: 'image', artifact: prepared.artifact, imageHash: prepared.imageHash, evidenceKind: 'embedded-asset',
          ...(alternate && { tablePreview: true as const }),
          ...(picture?.inkLayer && { inkComposite: true as const }),
          selection: picture?.inkLayer ? 'ink composite' : alternate ? 'saved table preview' : tableDirectory ? 'source image for table cell crops' : 'embedded image asset',
          metadata: { width: prepared.width, height: prepared.height, mimeType, renderer: 'embedded-asset', warnings: [], pageKind: 'embedded-asset' } }]);
      }
      const reason = imageRoute ? undefined : prepared?.reason ?? 'embedded-image-unavailable';
      const metaRoute = 'meta/' + directory + '/record.json';
      const meta = { sourcePage: slide ?? null, sourceObject: picture?.sourceObject, description: picture?.description,
        ...(picture?.title && { title: picture.title }), ...(picture?.modelPreview && { modelPreview: picture.modelPreview }),
        ...(picture?.ink && { ink: picture.ink }), ...(picture?.inkLayer && { inkLayer: picture.inkLayer }),
        provenance: picture?.prov ?? [],
        ...(prepared?.sourceImage && { sourceImage: prepared.sourceImage }),
        ...(tableDirectory && imageRoute && { imageRoute }),
        evidence: imageRoute ? 'embedded-asset' : 'unavailable', ...(imageRoute && { mimeType }), ...(reason ? { limitation: reason } : {}) };
      resources.push([metaRoute, { type: 'text', ...evidenceText(meta), raw: meta, selection: 'figure ' + id + ' provenance', representation: 'figure-metadata', references: [], alerts: [], processedUnits: 1, totalUnits: 1 }]);
      return { id, imageRoute, metaRoute, reason };
    };
    const bound: BoundReference[] = [];
    const bind = (reference: ResourceReference, sourceLine: number, offset = replacement.get(sourceLine)!.lines.length - 1) => {
      bound.push({ reference, sourceLine, offset });
      references.push(reference);
    };
    const { pairedPreviewByEmbedded, absorbedPreviewLines } = presentation && embeddedById.size > 0
      ? pairEmbeddedPreviews(entries, raw, embeddedById)
      : { pairedPreviewByEmbedded: new Map<string, PairedEmbeddedPreview>(), absorbedPreviewLines: new Set<number>() };

    for (const entry of entries) {
      const slide = entry.locations?.[0]?.page;
      const base = isPresentation(state.format) && slide ? `slides/${slide}` : '';
      if (entry.inkSource) {
        publishFigure(entry.inkSource.source, base, slide);
        if (entry.inkSource.folded) {
          replacement.set(entry.startLine, { end: entry.endLine, lines: [], markerOffset: 0 });
          continue;
        }
      }
      if (absorbedPreviewLines.has(entry.startLine)) {
        replacement.set(entry.startLine, { end: entry.endLine, lines: [], markerOffset: 0 });
        continue;
      }
      if (entry.repeatedFigures) {
        for (const picture of entry.repeatedFigures.pictures) publishFigure(picture, base, slide);
        replacement.set(entry.startLine, { end: entry.endLine, lines: [entry.repeatedFigures.marker], markerOffset: 0 });
        const { first } = entry.repeatedFigures;
        bind(ref(uri(`slides/${first}/reading.txt`), `Slide ${first} figures`, 'text'), entry.startLine);
        continue;
      }
      const first = original[entry.startLine - 1] ?? '';
      const tableMatch = /^#\/tables\/(\d+)$/.exec(entry.blockId ?? '');
      const pictureMatch = PICTURE_REF.exec(entry.blockId ?? '');
      const textMatch = presentation || embeddedById.size ? /^#\/texts\/(\d+)$/.exec(entry.blockId ?? '') : null;
      const poster = textMatch && raw.texts?.[Number(textMatch[1])]?.media?.previewPicture;
      const posterIndex = poster && PICTURE_REF.exec(poster)?.[1];
      if (posterIndex && slide) {
        const { imageRoute, id } = publishFigure(Number(posterIndex), base, slide);
        if (imageRoute) {
          replacement.set(entry.startLine, { end: entry.endLine, lines: original.slice(entry.startLine - 1, entry.endLine), markerOffset: 0 });
          bind({ ...ref(uri(imageRoute), `Media poster ${id}`, 'image'), role: 'poster', inline: false }, entry.startLine);
        }
      }
      const embeddedDocument = textMatch && embeddedById.get(raw.texts?.[Number(textMatch[1])]?.sourceObject ?? '');
      if (embeddedDocument) {
        const type = embeddedDocument.format.toUpperCase();
        const paired = pairedPreviewByEmbedded.get(embeddedDocument.sourceId);
        const publishedPreview = paired ? publishFigure(paired.pictureIndex, paired.base, paired.slide) : undefined;
        const previewRoute = publishedPreview?.imageRoute;
        const previewUnavailable = Boolean(paired && !previewRoute);
        embeddedPreviewMeta.set(embeddedDocument.sourceId, {
          ...(previewRoute ? { previewRoute } : {}),
          ...(previewUnavailable ? { previewUnavailable } : {}),
          ...(paired?.title ? { previewTitle: paired.title } : {}),
        });
        const details = embeddedMetaDetails(embeddedDocument, previewRoute, previewUnavailable, paired?.title);
        const formatted = formatEmbeddedMarker(type, embeddedDocument.uri, details, previewRoute, maxLineChars);
        replacement.set(entry.startLine, { end: entry.endLine, lines: [formatted.line], markerOffset: 0 });
        bind({ ...ref(embeddedDocument.uri, `Embedded ${type} document`, 'text'), inline: formatted.uriInline }, entry.startLine);
        if (publishedPreview) {
          if (previewRoute) {
            bind({
              ...ref(uri(previewRoute), `Embedded ${type} preview ${publishedPreview.id}`, 'image'),
              inline: formatted.previewInline,
            }, entry.startLine);
          } else {
            bind({
              label: `Embedded ${type} preview ${publishedPreview.id}`,
              uri: null,
              kind: 'image',
              status: 'unavailable',
              reason: publishedPreview.reason!,
              inline: true,
            }, entry.startLine);
          }
        }
      } else if (tableMatch && (presentation ? entry.label === 'table' : /^\[Table /.test(first))) {
        projectTableEntry({
          entry, tableMatch, base, slide, raw, book, presentation, format: state.format,
          maxLineChars, maxArtifactBytes: owner.config.maxArtifactBytes, slideObjects,
          evidenceText, uri, publishFigure, resources, alerts, tableAlertsBySourceLine, replacement, bind,
        });
      } else if (pictureMatch && (presentation ? entry.label === 'picture' : /^\[(?:Figure|EquationPreview) /.test(first))) {
        const eqPreview = /^\[EquationPreview /.test(first);
        const index = Number(pictureMatch[1]);
        const picture = raw.pictures?.[index], model = picture?.modelPreview;
        const ink = picture?.inkLayer ?? picture?.ink;
        const preview = previewLabel(picture?.previewName);
        const suffix = ink ? ' · ' + inkLabel(ink.traces) : preview ? ' · ' + preview : '';
        const tag = eqPreview ? 'equation preview' : model ? '3D model preview' : 'figure';
        const { id, imageRoute, reason } = publishFigure(index, base, slide);
        const caption = pictureCaption(picture);
        const head = imageRoute ? `${tag} ${displayRoute(imageRoute, 'read_image')}`
          : reason === EMBEDDED_IMAGE_RENDERER_UNAVAILABLE ? `${tag}: Sharp unavailable` : `${tag}: not extracted`;
        const prefix = entry.spatialPrefix && entry.spatialPrefix.length + head.length + 2 <= maxLineChars ? entry.spatialPrefix : '';
        const text = prefix + captionedMarker(head + suffix, caption, maxLineChars - prefix.length);
        if (!imageRoute && slide) entry.visualDetail = true;
        const compact = presentation && text.length > maxLineChars;
        const short = imageRoute ? `${tag} ${id}` : `${tag} not read`;
        const withSuffix = short.length + suffix.length + 2 <= maxLineChars;
        const marker = captionedMarker(withSuffix ? short + suffix : short, caption, maxLineChars);
        const intro = entry.spatialPrefix?.startsWith('[') && (!prefix || compact)
          ? [...inlineFlow(entry.spatialPrefix.trimEnd(), maxLineChars)] : [];
        if (compact && preview && !withSuffix) intro.push(...inlineFlow('[' + preview + ']', maxLineChars));
        const labels = picture?.previewLabels?.lines ?? [];
        const detail = previewLabelLines(labels, maxLineChars);
        replacement.set(entry.startLine, { end: entry.endLine, lines: [...intro, compact ? marker : text, ...detail], markerOffset: intro.length,
          ...(detail.length && { previewLabelOffset: intro.length + 1 }),
          ...(imageRoute && !compact && { availableFigure: true }) });
        if (imageRoute) bind({ ...ref(uri(imageRoute), caption?.text ?? `${eqPreview ? 'Equation preview' : model ? '3D model preview' : 'Figure'} ${id}${suffix}`, 'image'), inline: !compact }, entry.startLine, intro.length);
        else bind({ label: `${eqPreview ? 'Equation preview' : 'Figure'} ${id}`, uri: null, kind: 'image', status: 'unavailable', reason: reason!, inline: true }, entry.startLine, intro.length);
      }
    }
    // A complete equation replaces its poster in the text, but the poster
    // remains addressable by the slide's original picture ordinal.
    if (presentation) for (const [i, picture] of (raw.pictures ?? []).entries()) {
      if (!picture.equationPreview || picture.equationPreview === 'partial' || savedEquations.has(i)) continue;
      const slide = picture.prov?.[0]?.page_no;
      if (slide) publishFigure(i, 'slides/' + slide, slide);
    }
    if (presentation) placeSlidePictures(entries, original, raw, replacement, maxLineChars);
    ({ lines, blocks, rubyLines } = rebuildProjectedLines({
      original, entries, replacement, sourceRubyLines: index.rubyLines, presentation, maxLineChars,
      slideObjects, tableAlertsBySourceLine, bound, references, atomicLines, tableAlertExtents,
    }));
  }
  const embeddedRecords = publishEmbeddedInventory(embedded, embeddedPreviewMeta, state.format, slidePage, uri, resources, references);
  const tableMessages = new Set(tableAlertExtents.flatMap(({ facts }) => facts.map(item => item.message)));
  for (let index = alerts.length - 1; index >= 0; index--) {
    const item = alerts[index]!;
    if (!item.unit && !item.source && !item.lines && tableMessages.has(item.message)) alerts.splice(index, 1);
  }
  const extents = [...sheetSpans, ...tableAlertExtents.map(({ extent }) => extent)];
  const wrapped = safeLines(lines, isEbook(state.format) ? Number.MAX_SAFE_INTEGER : owner.config.readMaxLineLength,
    blocks, { extents, located: references, atomicLines });
  lines = wrapped.lines;
  for (const { facts, extent } of tableAlertExtents) {
    for (const item of facts) item.lines = [lineRange(extent.startLine, extent.endLine)];
  }
  if (inlineLoss) {
    const lossLines = inlineLossLines(blocks);
    if (lossLines) inlineLoss.lines = lossLines;
  }
  for (const [, resource] of resources) if (resource.type === 'text' && resource.blocks?.length) {
    resource.lines = safeLines(resource.lines, owner.config.readMaxLineLength, resource.blocks, {
      extents: resource.units?.spans, located: [...resource.references, ...resource.alerts],
    }).lines;
  }
  if (isWorkbook(state.format)) {
    if (sheetSpans.length) units = { kind: 'sheet', total: raw.sheets!.length, spans: sheetSpans };
  } else if (isPresentation(state.format)) {
    const spans = foldUnitSpans(blocks.map(block => ({ unit: block.locations?.[0]?.page, startLine: block.startLine, endLine: block.endLine })));
    const visual = new Map<number, ReturnType<typeof lineRange>[]>();
    const previews = new Map<number, ReturnType<typeof lineRange>[]>();
    const alreadyLocated = new Set(alerts.filter(item => item.code === 'PPTX_DIAGRAM_LAYOUT').map(item => item.unit?.index));
    for (const block of blocks) {
      const page = block.locations?.[0]?.page;
      if (!page) continue;
      if (block.previewText) {
        const ranges = previews.get(page) ?? [];
        ranges.push(lineRange(block.startLine, block.endLine));
        previews.set(page, ranges);
      }
      if (!block.visualDetail || alreadyLocated.has(page)) continue;
      const spans = visual.get(page) ?? [];
      spans.push(lineRange(block.startLine, block.endLine));
      visual.set(page, spans);
    }
    for (const [index, ranges] of previews) {
      alerts.push(alert('PPT_PREVIEW_TEXT', 'Text from saved equation previews. Formula layout follows the glyph and line positions.', 'info',
        { unit: { kind: 'slide', index }, lines: mergeRanges(ranges) }));
    }
    for (const [index, ranges] of visual) {
      alerts.push(alert('PPTX_VISUAL_DETAIL', 'Slide layout or visual content is only partly represented in the text.', 'info',
        { unit: { kind: 'slide', index }, lines: mergeRanges(ranges) }));
    }
    const recorded = metadata.pageCount ?? Math.max(0, ...Object.keys(raw.pages ?? {}).map(Number), ...spans.map(span => span.unit));
    const total = sourceSlideCount(alerts, recorded);
    if (total > 0) units = { kind: 'slide', total, spans };
  }
  if (linesByteLength(lines) > owner.config.maxArtifactBytes) fail('TOO_LARGE', 'Reading projection exceeds its budget.');
  const selection = label(state.format, undefined, state.recipe.selection);
  if (wrapped.unsplittable.length) alerts.push(alert('PROVENANCE_WRAPPED', `A wrapped source line splits ${wrapped.unsplittable.length} resource URI(s) across lines; those references are no longer resolvable from the text and the complete source structure remains available through the recorded data resources.`, 'warning', { count: wrapped.unsplittable.length }));
  const view: TextResource = { type: 'text', lines, blocks, selection, representation: isWorkbook(state.format) ? 'worksheet-cell-records' : 'structural-reading', ...(workbookCoverage ? { coverage: workbookCoverage } : {}),
    ...(workbookSheetFacts ? { workbookSheets: workbookSheetFacts } : {}),
    ...(workbookUnreadSheets?.length ? { unreadSheets: workbookUnreadSheets } : {}),
    ...(rubyLines ? { rubyLines } : {}),
    references: distinctReferences(references), alerts, ...(units ? { units } : {}), processedUnits: 1, totalUnits: 1,
    raw: slideObjects?.structure(raw) ?? raw };
  const pictureCount = book ? book.pictures.filter(ebookImageOccurrence).length
    : presentation ? [...standaloneSlidePictureCounts(raw, view.blocks).values()].reduce((n, count) => n + count, 0) : (raw.pictures?.length ?? 0);
  if (!isWorkbook(state.format)) view.sourceAccounting = extractionAccounting(alerts,
    pictureCount + (raw.tables ?? []).reduce((count, table) => count + (table.imageCells?.length ?? 0), 0),
    selection, uri('issues.txt'), uri('meta/report.json'));
  else {
    const hidden = workbookHiddenSummary(raw as WorkbookIR);
    if (hidden.count > 0) {
      view.sourceAccounting = {
        ...extractionAccounting(alerts, 0, selection, uri('issues.txt'), uri('meta/report.json')),
        hiddenCount: hidden.count,
        ...(hidden.summary ? { hiddenSummary: hidden.summary } : {}),
      };
    }
  }
  if (book) {
    if (book.media?.length) resources.push(...packageMediaResources(book.media, uri,
      { lineWidth: owner.config.readMaxLineLength, maxViewBytes: owner.config.maxArtifactBytes }, book.pictures));
    finalizeEbookProjection(book, raw, view, metadata, pictureResources, owner.config.readMaxLineLength, uri, resources, alerts);
  }
  if (presentation) {
    finalizePresentationProjection(raw, view, state.format, owner.config, slidePage, uri, resources);
  }
  if (prefix) {
    view.representation = `recalculated-${view.representation}`;
    for (const entry of resources) { entry[0] = prefix + entry[0]; if (entry[1].type === 'text') entry[1].representation = `recalculated-${entry[1].representation}`; }
  }
  return { view, resources, metadata, slideObjects, compatibilityAudit, embeddedRecords };
}

export function projectSlideReading(owner: Pick<DocumentResources, 'config' | 'registry'>, state: ResourceState,
  page: number, parsed: DerivedArtifact, pictureResources: PreparedPicture[], embedded?: EmbeddedOfficeReference[]) {
  const projection = projectReading(owner, state, parsed, pictureResources, '', page, embedded);
  const { metadata, view: original } = projection;
  const raw = original.raw as ExtractedStructure;
  const max = metadata.pageCount ?? Math.max(0, ...Object.keys(raw.pages ?? {}).map(Number));
  if (page > max) fail('PAGE_OUT_OF_RANGE', `Slide must be from 1 to ${max}.`);
  const selectedLines: string[] = [], selectedBlocks: LineBlock[] = [];
  const copied: CopiedLines[] = [];
  const slideObjects = projection.slideObjects!;
  for (const block of original.blocks ?? []) {
    if (!block.locations?.some(location => location.page === page)) continue;
    const startLine = selectedLines.length + 1;
    for (let number = block.startLine; number <= block.endLine; number++) selectedLines.push(original.lines[number - 1]!);
    selectedBlocks.push({ ...block, startLine, endLine: selectedLines.length });
    copied.push({ parentStart: block.startLine, parentEnd: block.endLine, childStart: startLine });
  }
  if (!selectedLines.length) fail('PAGE_TEXT_UNAVAILABLE', 'No reliable text projection was established for this source slide.');
  const selectedReferences = original.references.flatMap((reference): ResourceReference[] => {
    if (!reference.lines) return reference.scope ? [] : [{ ...reference }];
    const lines = rebaseOverParts(reference.lines, copied);
    return lines.length ? [{ ...reference, lines }] : [];
  });
  const slideUnit: AlertUnit = { kind: 'slide', index: page };
  const selectedAlerts = slideLeafAlerts(original.alerts, copied, selectedBlocks, slideUnit);
  const base = `slides/${page}`;
  const selectedRaw = sourceSlideRecord(raw, slideObjects, page);
  const view: TextResource = { type: 'text', lines: selectedLines, raw: selectedRaw, representation: 'source-slide-reading',
    references: selectedReferences, alerts: selectedAlerts, blocks: selectedBlocks, selection: label(state.format, page),
    units: singleUnit('slide', page, original.units?.total ?? max, selectedLines.length), processedUnits: 1, totalUnits: 1,
    sourceAccounting: extractionAccounting(selectedAlerts,
      (standaloneSlidePictureCounts(raw, selectedBlocks).get(page) ?? 0)
      + (raw.tables ?? []).filter(item => item.prov?.some(prov => prov.page_no === page)).reduce((count, item) => count + (item.imageCells?.length ?? 0), 0),
      `source slide ${page}`, owner.registry.uri(state.mount, 'issues.txt'), owner.registry.uri(state.mount, `meta/${base}/source-map.json`)) };
  const resources = projection.resources.filter(([route]) => route.startsWith(`${base}/`) || route.startsWith(`meta/${base}/`));
  const noteLines: string[] = [];
  for (const block of selectedBlocks) {
    if (block.contentLayer !== 'notes') continue;
    for (let lineNo = block.startLine; lineNo <= block.endLine; lineNo++) {
      noteLines.push((selectedLines[lineNo - 1] ?? '').replace(/^\[notes\]\s*/u, ''));
    }
  }
  if (noteLines.length) {
    resources.push([`${base}/notes.txt`, {
      type: 'text',
      lines: noteLines,
      selection: `slide ${page} speaker notes`,
      representation: 'slide-notes',
      references: [],
      alerts: [],
      processedUnits: 1,
      totalUnits: 1,
    }]);
    view.references.push({
      ...ref(owner.registry.uri(state.mount, `${base}/notes.txt`), `Slide ${page} speaker notes`, 'text'),
      inline: true,
      lines: [lineRange(1, selectedLines.length)],
    });
  }
  resources.push([`meta/${base}/report.json`, {
    type: 'text',
    lines: [],
    jsonText: true,
    raw: resourceReport(state, view, {
      nonText: presentationCoverage(selectedRaw.sourcePage ? [selectedRaw.sourcePage as import('./pptx/pptx-types.js').PptxPage] : [], 1),
      diagnostics: { slide: page, warnings: metadata.warnings ?? [] }, coverage: metadata.coverage,
      embedded: projection.embeddedRecords, compatibility: projection.compatibilityAudit,
    }),
    selection: view.selection,
    representation: 'diagnostics',
    references: [],
    alerts: [],
    processedUnits: 1,
    totalUnits: 1,
  }]);
  applyPresentationContentViews(raw, view, resources, page);
  resources.push([`${base}/reading.txt`, view]);
  return { view, resources, metadata };
}

export async function materializeReadingText(
  owner: Pick<DocumentResources, 'registry'>, state: ResourceState, resource: TextResource, raw: boolean, window?: EvidenceWindow, signal?: AbortSignal,
): Promise<TextResource> {
  if (resource.presentationEvidence) return materializePresentationEvidence(owner.registry, state, resource, raw, window, signal);
  if (resource.jsonText) return materializeJsonText(resource, resource.raw, window, signal);
  if (isEbook(state.format)) {
    resource = await materializeEbookBody(owner.registry, state, resource, window, signal);
    if (resource.ebookEvidence) return materializeEbookEvidence(owner.registry, state, resource, raw, window, signal);
  }
  if (resource.workbookEvidence && (raw || resource.workbookEvidence.text)) {
    const book = await readWorkbookEvidence(owner.registry, state, resource.workbookEvidence, signal);
    return { ...resource, ...(raw && { raw: book }),
      ...(resource.workbookEvidence.text && { lines: safeLines(Array.from(jsonLines(book)), state.recipe.lineWidth).lines }) };
  }
  if (!resource.rawArtifact && !resource.artifactText) return resource;
  const output = { ...resource };
  const loaded = new Map<string, Buffer>();
  const bytes = async (name: string) => { let value = loaded.get(name); if (!value) { value = await owner.registry.bytes(state, name); loaded.set(name, value); } return value; };
  let decoded: unknown;
  if (resource.artifactText && resource.representation === 'source-map') {
    const text = (await bytes(resource.artifactText)).toString('utf8');
    output.lines = split(text);
    if (raw && resource.rawArtifact) output.raw = JSON.parse(text);
    return output;
  }
  if (!isEbook(state.format) && !isWorkbook(state.format) && !isPresentation(state.format)) return resource;
  if (resource.artifactText && resource.artifactText === resource.rawArtifact) {
    decoded = JSON.parse((await bytes(resource.artifactText)).toString('utf8'));
    output.lines = safeLines(Array.from(jsonLines(decoded)), state.recipe.lineWidth).lines;
  } else if (resource.artifactText) output.lines = safeLines(split((await bytes(resource.artifactText)).toString('utf8')), state.recipe.lineWidth).lines;
  if (raw && resource.rawArtifact) output.raw = decoded ?? JSON.parse((await bytes(resource.rawArtifact)).toString('utf8'));
  return output;
}
