import { headingStarts } from './reading-navigation.js';
import { unitTitle } from './view/outline.js';
import { sheetReference } from './view/worksheet-reference.js';
import { workbookHiddenSummary } from './xlsx/workbook-hidden.js';
import type { PdfStructure } from './pdf/pdf-structure.js';
import { bookmarkLine, structureRoutes } from './pdf/pdf-structure-reading.js';

import type { LineBlock, WorkbookIR, WorksheetReading } from './grid-types.js';
import type {
  ExtractedStructure,
  PdfPageIndexEntry,
  ResourceReference,
  ResourceState,
  TextResource,
} from './resource-types.js';
import type { EmbeddedOfficeReference } from './office/embedded-office-resources.js';
import type { ParseMetadata } from './service-types.js';
import { lineRange } from './reading-facts.js';
import { quote } from './presentation/escape.js';

export interface CompactSourceMapEntry {
  lines: [number, number];
  unit?: number | string;
  label?: string;
  blockId?: string;
  mergedBlockIds?: string[];
  route?: string;
  sourceId?: string;
  nodePath?: unknown;
  bbox?: unknown;
  mapping?: string;
  page?: number;
  sheet?: string;
  range?: string;
  section?: number;
  href?: string;
  origin?: string;
  reason?: string;
  rules?: string[];
  contentLayer?: string;
  sourceFurniture?: Record<string, unknown>;
}

// Keep one element pending so even large, streamed evidence arrays have
// conventional trailing commas between records.
function* compactArray(key: string, items: Iterable<unknown>, optional: boolean) {
  let previous: string | undefined;
  for (const item of items) {
    if (previous === undefined) yield '  ' + JSON.stringify(key) + ': [';
    else yield previous + ',';
    previous = '    ' + JSON.stringify(item);
  }
  if (previous !== undefined) {
    yield previous;
    yield optional ? '  ],' : '  ]';
  } else if (!optional) yield '  ' + JSON.stringify(key) + ': []';
}

export function* compactSourceMapRows(
  header: Record<string, unknown>,
  entries: readonly CompactSourceMapEntry[],
  evidence: Record<string, Iterable<unknown>> = {},
) {
  yield '{';
  for (const [key, value] of Object.entries(header)) {
    if (value !== undefined) yield '  ' + JSON.stringify(key) + ': ' + JSON.stringify(value) + ',';
  }
  for (const [key, items] of Object.entries(evidence)) yield* compactArray(key, items, true);
  const sorted = [...entries].sort((a, b) => a.lines[0] - b.lines[0] || a.lines[1] - b.lines[1]);
  yield* compactArray('entries', sorted, false);
  yield '}';
}

export function compactSourceMapLines(header: Record<string, unknown>, entries: readonly CompactSourceMapEntry[]) {
  return [...compactSourceMapRows(header, entries)];
}

function mergedBbox(locations: readonly (NonNullable<LineBlock['locations']>[number] & { bbox?: unknown })[] | undefined): unknown {
  if (!locations?.length) return undefined;
  if (locations.length === 1) return locations[0]!.bbox;
  const boxes = locations
    .map(location => location.bbox as { l?: number; t?: number; r?: number; b?: number; coord_origin?: string } | undefined)
    .filter((box): box is { l: number; t: number; r: number; b: number; coord_origin?: string } =>
      Boolean(box && typeof box.l === 'number' && typeof box.t === 'number' && typeof box.r === 'number' && typeof box.b === 'number'));
  if (!boxes.length) return locations[0]!.bbox;
  const origin = boxes[0]!.coord_origin;
  if (boxes.some(box => box.coord_origin !== origin)) return locations[0]!.bbox;
  return {
    l: Math.min(...boxes.map(box => box.l)),
    t: Math.min(...boxes.map(box => box.t)),
    r: Math.max(...boxes.map(box => box.r)),
    b: Math.max(...boxes.map(box => box.b)),
    ...(origin !== undefined ? { coord_origin: origin } : {}),
  };
}

export function blockSourceMapEntries(blocks: readonly LineBlock[] | undefined): CompactSourceMapEntry[] {
  if (!blocks?.length) return [];
  const entries: CompactSourceMapEntry[] = [];
  for (const block of blocks) {
    const locations = block.locations as (NonNullable<LineBlock['locations']>[number] & { bbox?: unknown })[] | undefined;
    const loc = locations?.[0];
    const bbox = mergedBbox(locations);
    const unit = loc?.page ?? loc?.section ?? loc?.sheet;
    entries.push({
      lines: [block.startLine, block.endLine],
      ...(unit !== undefined ? { unit } : {}),
      ...(block.label ? { label: block.label } : {}),
      ...(block.blockId ? { blockId: block.blockId } : {}),
      ...(block.mergedBlockIds?.length ? { mergedBlockIds: block.mergedBlockIds } : {}),
      ...(block.mapping ? { mapping: block.mapping } : {}),
      ...(loc?.page !== undefined ? { page: loc.page } : {}),
      ...(loc?.section !== undefined ? { section: loc.section } : {}),
      ...(loc?.href !== undefined ? { href: loc.href } : {}),
      ...(loc?.sheet !== undefined ? { sheet: loc.sheet } : {}),
      ...(loc?.range !== undefined ? { range: loc.range } : {}),
      ...(bbox !== undefined ? { bbox } : {}),
      ...(typeof block.contentLayer === 'string' ? { contentLayer: block.contentLayer } : {}),
      ...(block.sourceFurniture && typeof block.sourceFurniture === 'object' ? { sourceFurniture: block.sourceFurniture as Record<string, unknown> } : {}),
    });
  }
  return entries.sort((a, b) => a.lines[0] - b.lines[0] || a.lines[1] - b.lines[1]);
}

export function buildCompactSourceMap(
  totalLines: number,
  blocks: readonly LineBlock[] | undefined,
): { raw: Record<string, unknown>; lines: string[] } {
  const entries = blockSourceMapEntries(blocks);
  const raw = { totalLines, entries, blocks: blocks ?? [] };
  const lines = compactSourceMapLines({ totalLines }, entries);
  return { raw, lines };
}

export function buildProvenancePayload(
  state: ResourceState,
  metadata?: ParseMetadata,
): Record<string, unknown> | undefined {
  const embedding = state.source.embedding;
  const converted = Boolean(metadata?.normalizedFormat || metadata?.normalization || state.format === 'doc' || state.format === 'ppt' || state.format === 'xls');
  if (!embedding && !converted) return undefined;
  return {
    format: state.format,
    originalSha256: state.source.sourceHash,
    originalRoute: `original.${state.format}`,
    ...(embedding ? {
      embedded: {
        parentAlias: embedding.parentAlias,
        depth: embedding.depth,
        bytes: embedding.bytes,
        ...(embedding.filename ? { filename: embedding.filename } : {}),
        rootSourceSha256: embedding.root.sourceHash,
      },
    } : {}),
    ...(converted ? {
      normalization: {
        sourceFormat: state.format,
        ...(metadata?.normalizedFormat ? { normalizedFormat: metadata.normalizedFormat } : {}),
        ...(metadata?.normalizedSha256 ? { normalizedSha256: metadata.normalizedSha256 } : {}),
        ...(metadata?.normalizerFingerprint ? { normalizerFingerprint: metadata.normalizerFingerprint } : {}),
        ...(metadata?.containerPreparation ? { containerPreparation: metadata.containerPreparation } : {}),
      },
    } : {}),
  };
}

export function buildWorkbookIndex(
  format: string,
  book: WorkbookIR,
  rootSheets: readonly WorksheetReading[] | undefined,
  rootLines: number,
  uri: (route: string) => string,
  prefix = '',
  hasProvenance = false,
  maxDefinedNamesInIndex = 50,
): TextResource {
  const sheets = book.sheets ?? [];
  const visibleCount = sheets.filter(s => !s.state || s.state === 'visible').length;
  const hiddenCount = sheets.length - visibleCount;
  const byIndex = new Map((rootSheets ?? []).map(sheet => [sheet.index, sheet]));
  const coveredCount = byIndex.size;
  const deferredCount = sheets.filter((sheet, i) => !byIndex.has(i + 1) || sheet.state && sheet.state !== 'visible').length;
  const hasFormulas = sheets.some(s => s.cells?.some(c => c.kind === 'formula'));
  const lines: string[] = [];
  const references: ResourceReference[] = [];
  const addRef = (route: string, label: string, kind: string, lineNumber: number) => {
    references.push({
      label,
      kind,
      status: 'available',
      uri: uri(route),
      reason: null,
      inline: true,
      lines: [lineRange(lineNumber)],
    });
  };
  lines.push(
    `[Summary] ${format.toUpperCase()} workbook | ${sheets.length} sheet${sheets.length === 1 ? '' : 's'} (${visibleCount} visible, ${hiddenCount} hidden) | ${prefix ? 'recalculated' : 'root'} reading: lines 1-${rootLines} (covers ${coveredCount}; ${deferredCount} unread/hidden)`,
  );
  if (hasProvenance) lines[0] += ['xls', 'ppt'].includes(format) ? ' | converted' : ' | embedded';
  lines.push('[Units]');
  for (let i = 0; i < sheets.length; i++) {
    const sheet = sheets[i]!;
    const idx = i + 1;
    const visibility = sheet.state ?? 'visible';
    const rootInfo = byIndex.get(idx);
    if (sheet.type === 'chartsheet' || sheet.sourceChartSheet) {
      const charts = sheet.objects?.flatMap(obj => obj.drawing?.charts ?? []) ?? [];
      const direct = charts.length === 1 && charts[0]?.rows?.length && !charts[0].hidden;
      const path = prefix + 'sheets/' + idx + (direct ? '/charts/1' : '');
      const status = !sheet.expanded ? (sheet.coverage === 'not-selected' ? 'unexpanded' : 'unparsed') : 'read ' + path;
      lines.push('- Chart sheet ' + idx + ' ' + quote(sheet.name, 80) + ' | ' + visibility + ' | ' + status);
      if (sheet.expanded) addRef(path + '/reading.txt', 'Chart sheet ' + idx, 'text', lines.length);
      continue;
    }
    const range = rootInfo?.range ?? sheet.selectedRange ?? sheet.contentRange ?? sheet.storedRange
      ?? (sheet.expanded === false ? 'unexpanded' : sheet.objects?.length ? 'no cell records' : 'empty');
    const location = rootInfo ? `lines ${rootInfo.startLine}-${rootInfo.endLine}` : 'unread';
    const features: string[] = [];
    if (rootInfo?.hasFormulas || sheet.cells?.some(c => c.kind === 'formula')) features.push('formulas');
    if (sheet.pivotTables?.length) features.push(`${sheet.pivotTables.length} pivot table${sheet.pivotTables.length === 1 ? '' : 's'}`);
    if (sheet.tables?.length) features.push(`${sheet.tables.length} table${sheet.tables.length === 1 ? '' : 's'}`);
    const drawings = sheet.objects?.filter(o => o.type !== 'tablePart' && o.type !== 'pivotTablePart').length ?? 0;
    if (drawings > 0) features.push(`${drawings} drawing/object${drawings === 1 ? '' : 's'}`);
    const pictures = sheet.objects?.flatMap(item => item.drawing?.pictures ?? []) ?? [];
    const picture = pictures.length === 1 && !pictures[0]!.hidden ? pictures[0] : undefined;
    const route = `${prefix}sheets/${idx}/reading.txt`;
    const featureText = features.length ? ` | ${features.join(', ')}` : '';
    const direct = drawings === 1 && !rootInfo?.range && !sheet.cells?.length && sheet.expanded && !sheet.sourceChartSheet && picture?.figureRoute;
    const target = direct ? 'read_image ' + direct : 'range=' + JSON.stringify(sheetReference(sheet.name));
    lines.push(`- Sheet ${idx} ${quote(sheet.name, 80)} | ${visibility} | ${range} | ${location}${featureText} | ${target}`);
    if (direct) addRef(direct, 'Sheet image', 'image', lines.length);
    else addRef(route, `Sheet ${idx} ${sheet.name}`, 'text', lines.length);
  }
  const rawDefinedNames = Array.isArray(book.definedNames) ? book.definedNames as Record<string, unknown>[] : [];
  const userDefinedNames = rawDefinedNames.filter(item => {
    const name = typeof item?.name === 'string' ? item.name.trim() : '';
    return Boolean(name) && !name.startsWith('_xlnm.');
  });
  if (userDefinedNames.length && maxDefinedNamesInIndex > 0) {
    lines.push(`## Defined Names (${userDefinedNames.length} non-builtin)`);
    for (const item of userDefinedNames.slice(0, maxDefinedNamesInIndex)) {
      const name = String(item.name).trim();
      const expr = typeof item.expression === 'string' ? item.expression.trim()
        : typeof item.formula === 'string' ? item.formula.trim()
        : typeof item.value === 'string' ? item.value.trim()
        : '';
      const hidden = item.hidden === '1' || item.hidden === 'true' || item.hidden === true ? ' [hidden]' : '';
      const localSheet = item.localSheetId !== undefined ? ` (sheet #${Number(item.localSheetId) + 1})` : '';
      lines.push(`- ${name}${localSheet}${hidden}${expr ? ` = ${expr.slice(0, 120)}` : ''}`);
    }
    if (userDefinedNames.length > maxDefinedNamesInIndex) {
      lines.push(`- ... +${userDefinedNames.length - maxDefinedNamesInIndex} more defined names`);
    }
  }
  lines.push('[Sub-resources]');
  const hidden = workbookHiddenSummary(book);
  if (hidden.count > 0) {
    lines.push(`- Hidden content (${hidden.summary ?? hidden.count}): ${prefix}hidden`);
    addRef(`${prefix}hidden/reading.txt`, 'Hidden workbook content', 'text', lines.length);
  }
  if (hasFormulas && !prefix) {
    lines.push('- Recalculate formulas: recalculate=true');
    addRef('recalculated/reading.txt', 'Recalculated workbook', 'text', lines.length);
  }
  lines.push(`- Issues: ${prefix}issues.txt`);
  addRef(`${prefix}issues.txt`, 'Workbook issues', 'text', lines.length);
  return {
    type: 'text',
    lines,
    selection: 'workbook index',
    representation: 'workbook-index',
    references,
    alerts: [],
    processedUnits: sheets.length,
    totalUnits: sheets.length,
  };
}

export function buildPresentationIndex(
  format: string,
  raw: ExtractedStructure,
  view: TextResource,
  embedded: readonly EmbeddedOfficeReference[],
  uri: (route: string) => string,
  hasProvenance = false,
): TextResource {
  const pages = raw.pages ?? {};
  const pageNumbers = Object.keys(pages).map(Number).filter(n => Number.isSafeInteger(n) && n > 0).sort((a, b) => a - b);
  const totalSlides = Math.max(view.units?.total ?? 0, pageNumbers.at(-1) ?? 0);
  const hiddenSlides = pageNumbers.filter(n => Boolean((pages[String(n)] as { hidden?: boolean } | undefined)?.hidden));
  const spansBySlide = new Map((view.units?.spans ?? []).map(span => [span.unit, span]));
  const lines: string[] = [];
  const references: ResourceReference[] = [];
  const addRef = (route: string, label: string, kind: string, lineNumber: number, absolute = false) => {
    references.push({
      label,
      kind,
      status: 'available',
      uri: absolute ? route : uri(route),
      reason: null,
      inline: true,
      lines: [lineRange(lineNumber)],
    });
  };
  lines.push(
    `[Summary] ${format.toUpperCase()} presentation | ${totalSlides} slide${totalSlides === 1 ? '' : 's'}${hiddenSlides.length ? ` (${hiddenSlides.length} hidden)` : ''} | ${view.lines.length} reading lines${embedded.length ? ` | ${embedded.length} embedded document${embedded.length === 1 ? '' : 's'}` : ''}`,
  );
  if (hasProvenance) lines[0] += ['xls', 'ppt'].includes(format) ? ' | converted' : ' | embedded';
  lines.push('[Units]');
  const blocksBySlide = new Map<number, LineBlock[]>();
  for (const block of view.blocks ?? []) {
    const slideNo = block.locations?.[0]?.page;
    if (slideNo === undefined) continue;
    const list = blocksBySlide.get(slideNo) ?? [];
    list.push(block);
    blocksBySlide.set(slideNo, list);
  }
  const embeddedBySlide = new Map<number, EmbeddedOfficeReference[]>();
  for (const item of embedded) {
    const list = embeddedBySlide.get(item.page) ?? [];
    list.push(item);
    embeddedBySlide.set(item.page, list);
  }
  const figureCounts = new Map<number, number>();
  for (const picture of raw.pictures ?? []) {
    for (const page of new Set(picture.prov?.map(p => p.page_no))) {
      if (page) figureCounts.set(page, (figureCounts.get(page) ?? 0) + 1);
    }
  }
  const headings = headingStarts(view);
  const emitSlideEntry = (slide: number) => {
    const span = spansBySlide.get(slide);
    const pageRecord = pages[String(slide)] as { hidden?: boolean } | undefined;
    const blocks = blocksBySlide.get(slide) ?? [];
    const rawTitle = span && unitTitle(view.lines, span.startLine, span.endLine, n => headings.has(n)).text;
    const title = rawTitle ? `: ${quote(rawTitle, 80)}` : '';
    const hidden = pageRecord?.hidden ? ' [HIDDEN]' : '';
    const lineSpan = span ? `lines ${span.startLine}-${span.endLine}` : 'unread';
    const extras: string[] = [];
    const tableBlocks = [...new Set(blocks.filter(b => b.mapping?.startsWith('source-table-')).map(b => b.blockId ?? b.startLine))];
    if (tableBlocks.length) extras.push(`${tableBlocks.length} table${tableBlocks.length === 1 ? '' : 's'}`);
    const figCount = figureCounts.get(slide) ?? 0;
    if (figCount) extras.push(`${figCount} figure${figCount === 1 ? '' : 's'}`);
    const hasNotes = blocks.some(b => b.contentLayer === 'notes');
    if (hasNotes) extras.push(`notes -> slides/${slide}/notes.txt`);
    const slideEmbedded = embeddedBySlide.get(slide) ?? [];
    if (slideEmbedded.length) extras.push(`${slideEmbedded.length} embedded ${slideEmbedded.map(e => e.format.toUpperCase()).join('/')}`);
    const suffix = extras.length ? ` | ${extras.join(', ')}` : '';
    lines.push(`- Slide ${slide} (${lineSpan})${title}${hidden}${suffix} | slides/${slide}/reading.txt`);
    addRef(`slides/${slide}/reading.txt`, `Slide ${slide}`, 'text', lines.length);
    if (hasNotes) addRef(`slides/${slide}/notes.txt`, `Slide ${slide} notes`, 'text', lines.length);
  };
  const validSections = (raw.sections ?? []).filter(s => s.slides.some(n => n >= 1 && n <= totalSlides));
  if (validSections.length) {
    const emitted = new Set<number>();
    for (const section of validSections) {
      const sectionSlides = section.slides.filter(n => n >= 1 && n <= totalSlides && !emitted.has(n));
      if (!sectionSlides.length) continue;
      const first = sectionSlides[0]!;
      const last = sectionSlides.at(-1)!;
      const rangeText = first === last ? `slide ${first}` : `slides ${first}-${last}`;
      lines.push(`## ${section.name} (${rangeText})`);
      for (const slide of sectionSlides) {
        emitted.add(slide);
        emitSlideEntry(slide);
      }
    }
    const remaining: number[] = [];
    for (let slide = 1; slide <= totalSlides; slide++) if (!emitted.has(slide)) remaining.push(slide);
    if (remaining.length) {
      lines.push('## Unsectioned');
      for (const slide of remaining) emitSlideEntry(slide);
    }
  } else {
    for (let slide = 1; slide <= totalSlides; slide++) {
      emitSlideEntry(slide);
    }
  }
  lines.push('[Sub-resources]', '- Issues: issues.txt');
  addRef('issues.txt', 'Presentation issues', 'text', lines.length);
  if (view.sourceAccounting?.hiddenCount) {
    lines.push(`- Hidden content (${view.sourceAccounting.hiddenSummary ?? view.sourceAccounting.hiddenCount}): hidden/reading.txt | all/reading.txt (or pass content="hidden" / content="all")`);
    addRef('hidden/reading.txt', 'Hidden presentation content', 'text', lines.length);
  }
  if (embedded.length) {
    lines.push('- Embedded documents (' + embedded.length + '): embedded/index.txt');
    addRef('embedded/index.txt', 'Embedded Office documents', 'text', lines.length);
  }
  return {
    type: 'text',
    lines,
    selection: 'presentation index',
    representation: 'presentation-index',
    references,
    alerts: [],
    processedUnits: totalSlides,
    totalUnits: totalSlides,
  };
}

export function buildPdfIndex(
  pageIndex: { pageCount: number; totalLines: number; pages: PdfPageIndexEntry[] },
  readingLines: readonly string[],
  diagnostics: { pages: { page: number; semanticQuality: string; alerts: { code: string; message: string; params?: Record<string, string | number> }[] }[] },
  uri: (route: string) => string,
  structure?: PdfStructure,
  hidden?: { count: number; summary?: string },
): TextResource {
  const byPage = new Map(diagnostics.pages.map(p => [p.page, p]));
  const noTextPages = diagnostics.pages.filter(p => p.alerts.some(a => a.code === 'PDF_NO_NATIVE_TEXT')).length;
  const lines: string[] = [];
  const references: ResourceReference[] = [];
  const addRef = (route: string, label: string, kind: string, lineNumber: number) => {
    references.push({
      label,
      kind,
      status: 'available',
      uri: uri(route),
      reason: null,
      inline: true,
      lines: [lineRange(lineNumber)],
    });
  };
  lines.push(
    `[Summary] PDF document | ${pageIndex.pageCount} physical page${pageIndex.pageCount === 1 ? '' : 's'} | ${pageIndex.totalLines} reading lines${noTextPages ? ` | ${noTextPages} page${noTextPages === 1 ? '' : 's'} without extractable text` : ''}`,
  );
  lines.push('[Units]');
  for (const entry of pageIndex.pages) {
    const diag = byPage.get(entry.page);
    const pageAlerts = diag?.alerts ?? [];
    const noText = pageAlerts.some(a => a.code === 'PDF_NO_NATIVE_TEXT');
    const visualGraphics = pageAlerts.find(a => a.code === 'PDF_VISUAL_GRAPHICS_PRESENT' || a.code === 'PDF_SPARSE_TEXT_OVER_IMAGE');
    const rebuiltTables = pageAlerts.filter(a => a.code === 'PDF_TABLE_REBUILT').length;
    const title = unitTitle(readingLines, entry.startLine, entry.endLine).text;
    const snippet = title && quote(title, 80);
    const notes: string[] = [];
    if (snippet) notes.push(snippet);
    if (entry.images?.length) notes.push(entry.images.length + ' image(s) — pages/' + entry.page + '/figures/index.txt');
    if (rebuiltTables) notes.push(`${rebuiltTables} ruled table${rebuiltTables === 1 ? '' : 's'}`);
    if (noText) {
      notes.push(`[NO NATIVE TEXT] pages/${entry.page}/image.png`);
    } else if (visualGraphics) {
      const pct = visualGraphics.params?.percent;
      notes.push(`graphics outside text${pct ? ` (${pct}% area)` : ''} — pages/${entry.page}/image.png`);
    }
    const detail = notes.length ? ` | ${notes.join(' | ')}` : '';
    lines.push(`- Page ${entry.page}: lines ${entry.startLine}-${entry.endLine}${detail} | pages/${entry.page}/reading.txt`);
    addRef(`pages/${entry.page}/reading.txt`, `Page ${entry.page} text`, 'text', lines.length);
    if (noText || visualGraphics) addRef(`pages/${entry.page}/image.png`, `Page ${entry.page} image`, 'image', lines.length);
  }
  lines.push('[Sub-resources]', '- Issues: issues.txt');
  addRef('issues.txt', 'PDF issue ledger', 'text', lines.length);
  if (hidden && hidden.count > 0) {
    lines.push(`- Hidden content (${hidden.summary ?? hidden.count}): hidden/reading.txt | all/reading.txt (or pass content="hidden" / content="all")`);
    addRef('hidden/reading.txt', 'Hidden PDF content', 'text', lines.length);
  }
  for (const item of structureRoutes(structure)()) {
    lines.push('- ' + item.label + ' — ' + item.route);
    addRef(item.route, item.label, 'text', lines.length);
  }
  if (structure?.incomplete) lines.push('[Partial PDF structure. Records unavailable or inspection limit reached]');
  for (const item of structure?.bookmarks ?? []) {
    lines.push(bookmarkLine(item));
    if (item.page) addRef('pages/' + item.page + '/reading.txt', item.title, 'text', lines.length);
  }
  return {
    type: 'text',
    lines,
    selection: 'PDF page index',
    representation: 'pdf-index',
    references,
    alerts: [],
    processedUnits: pageIndex.pageCount,
    totalUnits: pageIndex.pageCount,
  };
}

export function withBusinessResources(index: TextResource, resources: readonly [string, import('./resource-types.js').PublishedResource][],
  uri: (route: string) => string) {
  for (const [route, resource] of resources) {
    if (resource.type !== 'text' || !resource.itemCount ||
      !['comments.txt', 'links.txt', 'media/index.txt', 'embedded/index.txt'].includes(route)) continue;
    if (index.references.some(item => item.uri === uri(route))) continue;
    const line = index.lines.push(`- ${resource.selection} (${resource.itemCount}): ${route}`);
    index.references.push({ uri: uri(route), label: resource.selection ?? route, status: 'available', kind: 'text',
      inline: true, lines: [lineRange(line)], reason: null });
  }
  return index;
}
