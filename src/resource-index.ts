import type { PdfStructure } from './pdf-structure.js';
import { bookmarkLine, structureRoutes } from './pdf-structure-reading.js';

import { diagnosticWriter } from './diagnostic-text.js';
import type { LineBlock, WorkbookIR, WorksheetReading } from './grid-types.js';
import type {
  AlertImpact,
  ExtractedStructure,
  PdfPageIndexEntry,
  ResourceAlert,
  ResourceReference,
  ResourceState,
  TextResource,
} from './resource-types.js';
import type { EmbeddedOfficeReference } from './embedded-office-resources.js';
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

export function compactSourceMapLines(
  header: Record<string, unknown>,
  entries: readonly CompactSourceMapEntry[],
): string[] {
  const sorted = [...entries].sort((a, b) => a.lines[0] - b.lines[0] || a.lines[1] - b.lines[1]);
  const lines = ['{'];
  for (const [key, value] of Object.entries(header)) {
    if (value === undefined) continue;
    lines.push(`  ${JSON.stringify(key)}: ${JSON.stringify(value)},`);
  }
  if (!sorted.length) {
    lines.push('  "entries": []', '}');
    return lines;
  }
  lines.push('  "entries": [');
  for (let i = 0; i < sorted.length; i++) {
    const suffix = i + 1 < sorted.length ? ',' : '';
    lines.push(`    ${JSON.stringify(sorted[i])}${suffix}`);
  }
  lines.push('  ]', '}');
  return lines;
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
  serializerVersion: string,
  totalLines: number,
  blocks: readonly LineBlock[] | undefined,
): { raw: Record<string, unknown>; lines: string[] } {
  const entries = blockSourceMapEntries(blocks);
  const raw = { serializerVersion, totalLines, entries, blocks: blocks ?? [] };
  const lines = compactSourceMapLines({ serializerVersion, totalLines }, entries);
  return { raw, lines };
}

function impactRank(impact: AlertImpact | undefined): number {
  switch (impact) {
    case 'blocking': return 0;
    case 'degraded': return 1;
    case 'deferred-visual': return 2;
    default: return 3;
  }
}

export function impactBucket(alert: ResourceAlert): AlertImpact {
  if (alert.impact) return alert.impact;
  if (alert.severity === 'error') return 'blocking';
  if (alert.severity === 'warning') return 'degraded';
  return 'none';
}

export function issueCountLabel(count: number) {
  return count + (count === 1 ? ' issue' : ' issues');
}

export function buildIssuesLedger(alerts: readonly ResourceAlert[]): { lines: string[]; counts: Record<AlertImpact, number> } {
  const counts: Record<AlertImpact, number> = { blocking: 0, degraded: 0, 'deferred-visual': 0, none: 0 };
  if (!alerts.length) {
    return { lines: ['No reading issues recorded'], counts };
  }
  const grouped = new Map<AlertImpact, ResourceAlert[]>();
  for (const item of alerts) {
    const bucket = impactBucket(item);
    counts[bucket] += 1;
    const list = grouped.get(bucket) ?? [];
    list.push(item);
    grouped.set(bucket, list);
  }
  const lines: string[] = [
    `[Summary] ${issueCountLabel(alerts.length)} (blocking: ${counts.blocking}, degraded: ${counts.degraded}, deferred-visual: ${counts['deferred-visual']}, info: ${counts.none})`,
  ];
  const add = diagnosticWriter(lines);
  const order: AlertImpact[] = ['blocking', 'degraded', 'deferred-visual', 'none'];
  for (const impact of order) {
    const bucket = grouped.get(impact);
    if (!bucket?.length) continue;
    lines.push(`[${impact === 'none' ? 'info' : impact}]`);
    const sorted = [...bucket].sort((a, b) => impactRank(a.impact) - impactRank(b.impact) || a.code.localeCompare(b.code));
    for (const item of sorted) {
      const location: string[] = [];
      if (item.unit) location.push(`${item.unit.kind} ${item.unit.index}`);
      if (item.lines?.length) {
        const first = item.lines[0]!;
        location.push(first.start === first.end ? `line ${first.start}` : `lines ${first.start}-${first.end}`);
      }
      if (item.source) location.push(item.source);
      const where = location.length ? ` (${location.join('; ')})` : '';
      const prefix = item.unit?.kind === 'page' ? `Physical page ${item.unit.index}: ` : '';
      const detail = prefix && item.message.startsWith(prefix) ? item.message.slice(prefix.length) : item.message;
      add(`- ${item.code}${where}`, item.code, detail);
    }
  }
  return { lines, counts };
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
  const deferredCount = Math.max(0, sheets.length - coveredCount);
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
    `[Summary] ${format.toUpperCase()} workbook | ${sheets.length} sheet${sheets.length === 1 ? '' : 's'} (${visibleCount} visible, ${hiddenCount} hidden) | ${prefix ? 'recalculated' : 'root'} reading: lines 1-${rootLines} (covers ${coveredCount}; ${deferredCount} deferred/hidden)`,
  );
  lines.push('[Explore & Provenance]');
  if (hasFormulas && !prefix) {
    lines.push('- Recalculate formulas: recalculated/reading.txt (or pass recalculate=true)');
    addRef('recalculated/reading.txt', 'Recalculated workbook', 'text', lines.length);
  }
  lines.push(`- Coverage & truncation audit: ${prefix}audit.json | Full IR: ${prefix}data.json | Issues: ${prefix}issues.txt | Diagnostics: ${prefix}diagnostics.json`);
  addRef(`${prefix}audit.json`, 'Workbook audit', 'data', lines.length);
  addRef(`${prefix}data.json`, 'Workbook full IR', 'data', lines.length);
  addRef(`${prefix}issues.txt`, 'Workbook issues', 'text', lines.length);
  addRef(`${prefix}diagnostics.json`, 'Workbook diagnostics', 'data', lines.length);
  if (hasProvenance && !prefix) {
    lines.push('- Conversion/embedding provenance: provenance.json');
    addRef('provenance.json', 'Workbook provenance', 'data', lines.length);
  }
  lines.push(`[Worksheets] (read via ${prefix}sheets/<N>/reading.txt or pass range="<sheet name>" on root URI)`);
  for (let i = 0; i < sheets.length; i++) {
    const sheet = sheets[i]!;
    const idx = i + 1;
    const visibility = sheet.state ?? 'visible';
    const rootInfo = byIndex.get(idx);
    const range = rootInfo?.range ?? sheet.selectedRange ?? sheet.contentRange ?? sheet.storedRange ?? 'empty';
    const location = rootInfo ? `lines ${rootInfo.startLine}-${rootInfo.endLine}` : 'not in root reading';
    const features: string[] = [];
    if (rootInfo?.hasFormulas || sheet.cells?.some(c => c.kind === 'formula')) features.push('formulas');
    if (sheet.pivotTables?.length) features.push(`${sheet.pivotTables.length} pivot table${sheet.pivotTables.length === 1 ? '' : 's'}`);
    if (sheet.tables?.length) features.push(`${sheet.tables.length} table${sheet.tables.length === 1 ? '' : 's'}`);
    const drawings = sheet.objects?.filter(o => o.type !== 'tablePart' && o.type !== 'pivotTablePart').length ?? 0;
    if (drawings > 0) features.push(`${drawings} drawing/object${drawings === 1 ? '' : 's'} (inspect ${prefix}sheets/${idx}/image.png)`);
    const route = `${prefix}sheets/${idx}/reading.txt`;
    const featureText = features.length ? ` | ${features.join(', ')}` : '';
    lines.push(`- Sheet ${idx} ${quote(sheet.name, 80)} | ${visibility} | ${range} | ${location}${featureText} | ${route}`);
    addRef(route, `Sheet ${idx} ${sheet.name}`, 'text', lines.length);
  }
  const rawDefinedNames = Array.isArray(book.definedNames) ? book.definedNames as Record<string, unknown>[] : [];
  const userDefinedNames = rawDefinedNames.filter(item => {
    const name = typeof item?.name === 'string' ? item.name.trim() : '';
    return Boolean(name) && !name.startsWith('_xlnm.');
  });
  if (userDefinedNames.length && maxDefinedNamesInIndex > 0) {
    lines.push(`[Defined Names] (${userDefinedNames.length} non-builtin)`);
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
      lines.push(`- ... +${userDefinedNames.length - maxDefinedNamesInIndex} more defined names in ${prefix}data.json`);
      addRef(`${prefix}data.json`, 'Workbook full IR', 'data', lines.length);
    }
  }
  return {
    type: 'text',
    lines,
    selection: 'workbook index',
    representation: 'workbook-index-v5',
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
  lines.push('[Explore & Provenance]');
  const exploreParts = ['Issue ledger: issues.txt', 'Diagnostics & compatibility audit: diagnostics.json', 'Line-to-slide map: source-map.json'];
  if (embedded.length) exploreParts.unshift('Embedded documents: embedded-documents/index.txt');
  if (hasProvenance) exploreParts.push('Provenance: provenance.json');
  lines.push(`- ${exploreParts.join(' | ')}`);
  if (embedded.length) addRef('embedded-documents/index.txt', 'Embedded Office documents', 'data', lines.length);
  addRef('issues.txt', 'Presentation issues', 'text', lines.length);
  addRef('diagnostics.json', 'Presentation diagnostics', 'data', lines.length);
  addRef('source-map.json', 'Presentation source map', 'data', lines.length);
  if (hasProvenance) addRef('provenance.json', 'Presentation provenance', 'data', lines.length);
  lines.push('[Slides] (text: slides/<N>/reading.txt | visual: slides/<N>/image.png)');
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
  const emitSlideEntry = (slide: number) => {
    const span = spansBySlide.get(slide);
    const pageRecord = pages[String(slide)] as { hidden?: boolean } | undefined;
    const blocks = blocksBySlide.get(slide) ?? [];
    const titleBlock = blocks.find(b => b.label === 'title' || b.label === 'section_header');
    let rawTitle = titleBlock ? (view.lines[titleBlock.startLine - 1] ?? '').replace(/^#+\s*/, '').trim() : '';
    if (!rawTitle && span) {
      for (let lineNo = span.startLine; lineNo <= span.endLine; lineNo++) {
        const text = (view.lines[lineNo - 1] ?? '').replace(/^#+\s*/, '').trim();
        if (!text || /^\[(?:Slide\s+\d+|figure\b|table\b|notes\b|embedded\b)/i.test(text)) continue;
        rawTitle = text;
        break;
      }
    }
    const title = rawTitle ? `: ${quote(rawTitle, 80)}` : '';
    const hidden = pageRecord?.hidden ? ' [HIDDEN]' : '';
    const lineSpan = span ? `lines ${span.startLine}-${span.endLine}` : 'not in root reading';
    const extras: string[] = [];
    const tableBlocks = blocks.filter(b => b.mapping?.startsWith('source-table-'));
    if (tableBlocks.length) extras.push(`${tableBlocks.length} table${tableBlocks.length === 1 ? '' : 's'} (slides/${slide}/tables/1/grid.txt)`);
    const figCount = (raw.pictures ?? []).filter(p => p.prov?.some(pr => pr.page_no === slide)).length;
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
  if (embedded.length) {
    lines.push('[Embedded Documents]');
    for (const item of embedded) {
      lines.push(`- Slide ${item.page} object ${item.ordinal} (${item.format.toUpperCase()}): ${item.uri}`);
      addRef(item.uri, `Embedded ${item.format.toUpperCase()} document`, 'text', lines.length, true);
    }
  }
  return {
    type: 'text',
    lines,
    selection: 'presentation index',
    representation: 'presentation-index-v5',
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
  lines.push('[Explore & Provenance]');
  lines.push('- Issue summary: issues.txt | Diagnostics: diagnostics.json | Line-to-bbox map: source-map.json | Native text IR: data.json');
  addRef('issues.txt', 'PDF issue ledger', 'text', lines.length);
  addRef('diagnostics.json', 'PDF diagnostics', 'data', lines.length);
  addRef('source-map.json', 'PDF source map', 'data', lines.length);
  addRef('data.json', 'PDF native text', 'data', lines.length);
  if (structure) {
    for (const item of structureRoutes(structure)()) {
      const { route } = item;
      lines.push('- ' + item.label + ' — ' + route);
      addRef(route, item.label, 'text', lines.length);
    }
    lines.push('- PDF navigation and annotation records — structure.json');
    addRef('structure.json', 'PDF navigation and annotations', 'data', lines.length);
    if (structure.incomplete) lines.push('[Partial PDF structure: some records were unavailable or exceeded the inspection budget.]');
    if (structure.bookmarks.length) lines.push('[Bookmarks]');
    for (const item of structure.bookmarks) {
      lines.push(bookmarkLine(item));
      if (item.page) addRef('pages/' + item.page + '/reading.txt', item.title, 'text', lines.length);
    }
  }
  lines.push('[Pages] (text: pages/<N>/reading.txt | visual: pages/<N>/image.png or view="image", pages="<N>")');
  for (const entry of pageIndex.pages) {
    const diag = byPage.get(entry.page);
    const pageAlerts = diag?.alerts ?? [];
    const noText = pageAlerts.some(a => a.code === 'PDF_NO_NATIVE_TEXT');
    const visualGraphics = pageAlerts.find(a => a.code === 'PDF_VISUAL_GRAPHICS_PRESENT' || a.code === 'PDF_SPARSE_TEXT_OVER_IMAGE');
    const rebuiltTables = pageAlerts.filter(a => a.code === 'PDF_TABLE_REBUILT').length;
    let snippet = '';
    for (let i = entry.startLine; i <= Math.min(entry.endLine, readingLines.length); i++) {
      const candidate = (readingLines[i - 1] ?? '').trim();
      if (!candidate || candidate.startsWith('[page ') || candidate.startsWith('[')) continue;
      snippet = quote(candidate, 80);
      break;
    }
    const notes: string[] = [];
    if (snippet) notes.push(snippet);
    if (entry.images?.length) notes.push(entry.images.length + ' image(s) — pages/' + entry.page + '/figures/index.txt');
    if (rebuiltTables) notes.push(`${rebuiltTables} ruled table${rebuiltTables === 1 ? '' : 's'}`);
    if (noText) {
      notes.push(`[NO NATIVE TEXT] -> read pages/${entry.page}/image.png`);
    } else if (visualGraphics) {
      const pct = visualGraphics.params?.percent;
      notes.push(`visual graphics outside text${pct ? ` (${pct}% area)` : ''} -> verify pages/${entry.page}/image.png`);
    }
    const detail = notes.length ? ` | ${notes.join(' | ')}` : '';
    lines.push(`- Page ${entry.page}: lines ${entry.startLine}-${entry.endLine}${detail} | pages/${entry.page}/reading.txt`);
    addRef(`pages/${entry.page}/reading.txt`, `Page ${entry.page} text`, 'text', lines.length);
    if (noText || visualGraphics) addRef(`pages/${entry.page}/image.png`, `Page ${entry.page} image`, 'image', lines.length);
  }
  return {
    type: 'text',
    lines,
    selection: 'PDF page index',
    representation: 'pdf-index-v5',
    references,
    alerts: [],
    processedUnits: pageIndex.pageCount,
    totalUnits: pageIndex.pageCount,
  };
}
