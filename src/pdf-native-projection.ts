import type { PdfLayout, PdfLineLocation } from './pdf-native-layout.js';
import type { PdfiumBox } from './pdfium-engine.js';
import { projectPdfLineText } from './pdf-native-line-text.js';
import type { PdfPanelLine } from './pdf-native-panels.js';
import type { PdfProjectionPolicy } from './pdf-native-policy.js';
import { decodePdfPuaFragment, type PdfPuaAudit, type PuaMapping, type PuaMarker } from './pdf-native-pua.js';
import { pdfSourceLines, pdfWhitespaceOnly } from './pdf-native-source.js';
import type { PdfOffsetRange } from './pdf-native-source.js';
import { pdfTableSourceRange, renderPdfTableRow, type PdfTableRow } from './pdf-native-ruled-table.js';
import { pdfRasterRegionNote, type PdfRasterRegion } from './pdf-native-raster-regions.js';

type GeneratedReason = 'page-marker' | 'visual-only-page' | 'declared-empty-page' | 'layout-region-marker' | 'masked-raster-regions';
type SourceMapping = Partial<PdfLineLocation> & {
  page: number; origin: 'source'; mapping: 'physical-page-only'; sourceLine: number; rules: string[];
  bbox: PdfLineLocation['bbox']; puaMappings?: PuaMapping[]; unmappedPuaMarkers?: PuaMarker[];
  transformationScope?: 'source-line-before-wrap';
  declarationRange?: PdfOffsetRange;
  sourceRangeUtf16?: PdfOffsetRange;
  panel?: number;
};
type TableMapping = PdfTableRow & {
  page: number; origin: 'source'; mapping: 'physical-page-only'; rules: ['ruled-table-row']; contentLayer: 'body';
  coordinateOrigin: 'TOPLEFT'; unit: 'pdf-point'; bboxScope: 'source-table-row';
};
export type PdfLineMapping = SourceMapping | TableMapping
  | { page: number; origin: 'generated'; reason: GeneratedReason; contentLayer?: string }
  | { page: number; origin: 'generated'; reason: 'panel-marker'; panel: number; bbox: PdfiumBox; coordinateOrigin: 'TOPLEFT'; unit: 'pdf-point' };

function bySourceLine<T extends { sourceLine: number }>(records: readonly T[]): Map<number, T[]> {
  const result = new Map<number, T[]>();
  for (const record of records) {
    const line = result.get(record.sourceLine);
    if (line) line.push(record);
    else result.set(record.sourceLine, [record]);
  }
  return result;
}

function fragmentEvidence<T extends { sourceOffsetUtf16: number }>(records: T[] | undefined, fragment?: PdfPanelLine): T[] | undefined {
  if (!records || !fragment) return records;
  const boundary = (offset: number) => {
    let low = 0, high = records.length;
    while (low < high) {
      const middle = (low + high) >>> 1;
      if (records[middle]!.sourceOffsetUtf16 < fragment.sourceLineOffsetUtf16 + offset) low = middle + 1;
      else high = middle;
    }
    return low;
  };
  const start = boundary(fragment.sourceRangeUtf16[0]), end = boundary(fragment.sourceRangeUtf16[1]);
  if (start < end) return records.slice(start, end);
}

export function* projectNativePdfPage(text: string, page: number, policy: PdfProjectionPolicy, pua: PdfPuaAudit, layout?: PdfLayout,
  declarationLines?: ReadonlyMap<number, PdfOffsetRange>, declaredEmpty = false,
  table?: readonly PdfTableRow[], rasterRegions?: readonly PdfRasterRegion[]): Generator<[string, PdfLineMapping]> {
  yield [`[page ${page}]`, { page, origin: 'generated', reason: 'page-marker' }];
  if (rasterRegions?.length) {
    const above = rasterRegions.filter(region => region.placement === 'above-text').length;
    yield [pdfRasterRegionNote(page, above, rasterRegions.length - above), { page, origin: 'generated', reason: 'masked-raster-regions' }];
  }
  if (!pua.rawPrivateUseCharacters && pdfWhitespaceOnly(text)) {
    if (declaredEmpty) {
      yield ['[no reading text; page contains a blank text alternative]', { page, origin: 'generated', reason: 'declared-empty-page' }];
      return;
    }
    yield ['[visual-only page; image read required]', { page, origin: 'generated', reason: 'visual-only-page', contentLayer: 'visual-only' }];
  }
  if (!text) return;

  const lines = pdfSourceLines(text);
  const normalized = text.includes('\r');
  const mappings = bySourceLine(pua.mappings), markers = bySourceLine(pua.unmappedMarkers);
  const tableRange = table && pdfTableSourceRange(table);
  const panels = table ? undefined : layout?.panels;
  const decoded = new Map(panels ? pua.mappings.map(mapping => [mapping.sourceOffsetUtf16, mapping.decoded]) : []);
  let current = 'body';
  let currentPanel: number | undefined;
  for (let ordinal = 0; ordinal < (panels?.lines.length ?? lines.length); ordinal++) {
    const fragment = panels?.lines[ordinal];
    const sourceLine = fragment?.sourceLine ?? layout?.order[ordinal] ?? ordinal + 1;
    const rawLine = lines[sourceLine - 1]!;
    const lineLocation = layout?.lines.get(sourceLine);
    const location: PdfLineLocation | undefined = fragment ? { contentLayer: fragment.panel === undefined ? 'page-margin' : 'body', bbox: fragment.bbox,
      coordinateOrigin: 'TOPLEFT', unit: 'pdf-point', bboxScope: 'source-native-line-fragment', layoutEvidence: 'framed-panel-glyph-position',
      inlineSourceRangesUtf16: lineLocation?.inlineSourceRangesUtf16 } : lineLocation;
    const { inlineSourceRangesUtf16, ...position } = location ?? {};
    const line = inlineSourceRangesUtf16?.map(([start, end]) => rawLine.slice(start, end)).join('')
      ?? (fragment ? decodePdfPuaFragment(panels!.sourceLines[sourceLine - 1]!.slice(...fragment.sourceRangeUtf16),
        fragment.sourceLineOffsetUtf16 + fragment.sourceRangeUtf16[0], decoded) : rawLine);
    if (fragment?.panel !== undefined && fragment.panel !== currentPanel) {
      currentPanel = fragment.panel;
      yield [`[panel ${currentPanel}]`, { page, origin: 'generated', reason: 'panel-marker', panel: currentPanel,
        bbox: panels!.frames[currentPanel - 1]!, coordinateOrigin: 'TOPLEFT', unit: 'pdf-point' }];
    }
    const contentLayer = location?.contentLayer ?? 'body';
    if (contentLayer !== current) {
      current = contentLayer;
      if (!fragment || contentLayer === 'page-margin' && currentPanel !== undefined) {
        yield [`[${current}]`, { page, origin: 'generated', reason: 'layout-region-marker', contentLayer }];
      }
    }
    if (table && tableRange && sourceLine === tableRange[0]) {
      for (const row of table) yield [renderPdfTableRow(row, lines), {
        page, origin: 'source', mapping: 'physical-page-only', rules: ['ruled-table-row'], contentLayer: 'body',
        coordinateOrigin: 'TOPLEFT', unit: 'pdf-point', bboxScope: 'source-table-row', ...row,
      }];
      ordinal += tableRange[1] - sourceLine - 1;
      continue;
    }
    const puaMappings = fragmentEvidence(mappings.get(sourceLine), fragment), unmappedPuaMarkers = fragmentEvidence(markers.get(sourceLine), fragment);
    const rules: string[] = [];
    if (fragment) rules.push('framed-panel-fragment');
    const declarationRange = declarationLines?.get(sourceLine);
    if (declarationRange) rules.push('source-declared-text');
    if (inlineSourceRangesUtf16) rules.push('horizontal-glyph-order');
    if (normalized) rules.push('normalize-newlines');
    if (puaMappings) rules.push('font-pua-decode');
    if (unmappedPuaMarkers) rules.push('font-pua-marker');
    for (const part of projectPdfLineText(line, policy, Boolean(panels))) {
      const evidence = part.continued ? {} : { ...(inlineSourceRangesUtf16 && { inlineSourceRangesUtf16, transformationScope: 'source-line-before-wrap' as const }),
        ...(puaMappings ? { puaMappings, transformationScope: 'source-line-before-wrap' as const } : {}),
        ...(unmappedPuaMarkers ? { unmappedPuaMarkers, transformationScope: 'source-line-before-wrap' as const } : {}) };
      yield [part.value, { page, origin: 'source', mapping: 'physical-page-only', sourceLine, rules: rules.concat(part.rules), bbox: null, ...position, ...evidence,
        ...(fragment && { sourceRangeUtf16: fragment.sourceRangeUtf16, panel: fragment.panel }),
        ...(declarationRange && { declarationRange, transformationScope: 'source-line-before-wrap' }) }];
    }
  }
}
