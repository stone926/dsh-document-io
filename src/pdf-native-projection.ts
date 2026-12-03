import { escapePdfControls } from './pdf-native-diagnostics.js';
import type { PdfLayout, PdfLineLocation } from './pdf-native-layout.js';
import type { PdfProjectionPolicy } from './pdf-native-policy.js';
import type { PdfPuaAudit, PuaMapping, PuaMarker } from './pdf-native-pua.js';
import { expandPdfTabs, pdfSourceLines, pdfWhitespaceOnly } from './pdf-native-source.js';
import type { PdfOffsetRange } from './pdf-native-source.js';
import { renderPdfTableRow, type PdfTableRow } from './pdf-native-ruled-table.js';
import { pdfRasterRegionNote, type PdfRasterRegion } from './pdf-native-raster-regions.js';

type GeneratedReason = 'page-marker' | 'visual-only-page' | 'declared-empty-page' | 'layout-region-marker' | 'masked-raster-regions';
type SourceMapping = Partial<PdfLineLocation> & {
  page: number; origin: 'source'; mapping: 'physical-page-only'; sourceLine: number; rules: string[];
  bbox: PdfLineLocation['bbox']; puaMappings?: PuaMapping[]; unmappedPuaMarkers?: PuaMarker[];
  transformationScope?: 'source-line-before-wrap';
  declarationRange?: PdfOffsetRange;
};
type TableMapping = PdfTableRow & {
  page: number; origin: 'source'; mapping: 'physical-page-only'; rules: ['ruled-table-row']; contentLayer: 'body';
  coordinateOrigin: 'TOPLEFT'; unit: 'pdf-point'; bboxScope: 'source-table-row';
};
export type PdfLineMapping = SourceMapping | TableMapping | { page: number; origin: 'generated'; reason: GeneratedReason; contentLayer?: string };

const reservedMarker = /^[\s\u0085\u001c-\u001f]*\[page [0-9]+\][\s\u0085\u001c-\u001f]*$/u;

function* wrap(text: string, width: number, continuationPrefix: string): Generator<string> {
  let capacity = width - 1, start = 0, end = 0;
  for (const character of text) {
    if (end - start + character.length > capacity) {
      yield text.slice(start, end);
      start = end;
      capacity = width - continuationPrefix.length - 1;
    }
    end += character.length;
  }
  yield text.slice(start);
}

function bySourceLine<T extends { sourceLine: number }>(records: readonly T[]): Map<number, T[]> {
  const result = new Map<number, T[]>();
  for (const record of records) {
    const line = result.get(record.sourceLine);
    if (line) line.push(record);
    else result.set(record.sourceLine, [record]);
  }
  return result;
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
  const { continuationPrefix } = policy;
  const width = Math.min(policy.lineWidth, policy.maxLineChars);
  const mappings = bySourceLine(pua.mappings), markers = bySourceLine(pua.unmappedMarkers);
  let current = 'body';
  for (let ordinal = 0; ordinal < lines.length; ordinal++) {
    const sourceLine = layout ? layout.order[ordinal]! : ordinal + 1;
    const rawLine = lines[sourceLine - 1]!;
    const location = layout?.lines.get(sourceLine);
    const { inlineSourceRangesUtf16, ...position } = location ?? {};
    const line = inlineSourceRangesUtf16?.map(([start, end]) => rawLine.slice(start, end)).join('') ?? rawLine;
    const contentLayer = location?.contentLayer ?? 'body';
    if (contentLayer !== current) {
      current = contentLayer;
      yield [`[${current}]`, { page, origin: 'generated', reason: 'layout-region-marker', contentLayer }];
    }
    if (table && sourceLine === table[0]?.sourceLineRange[0]) {
      for (const row of table) yield [renderPdfTableRow(row.cells, lines), {
        page, origin: 'source', mapping: 'physical-page-only', rules: ['ruled-table-row'], contentLayer: 'body',
        coordinateOrigin: 'TOPLEFT', unit: 'pdf-point', bboxScope: 'source-table-row', ...row,
      }];
      ordinal += table.at(-1)!.sourceLineRange[1] - sourceLine - 1;
      continue;
    }
    const puaMappings = mappings.get(sourceLine), unmappedPuaMarkers = markers.get(sourceLine);
    const rules: string[] = [];
    const declarationRange = declarationLines?.get(sourceLine);
    if (declarationRange) rules.push('source-declared-text');
    if (inlineSourceRangesUtf16) rules.push('horizontal-glyph-order');
    if (normalized) rules.push('normalize-newlines');
    if (puaMappings) rules.push('font-pua-decode');
    if (unmappedPuaMarkers) rules.push('font-pua-marker');
    const expanded = expandPdfTabs(line);
    if (expanded !== line) rules.push('expand-tabs');
    const escaped = escapePdfControls(expanded);
    if (escaped !== expanded) rules.push('visible-control-escape');
    const wrapped = escaped.length + Number(reservedMarker.test(escaped)) > width;
    let part = 0;
    for (let value of wrapped ? wrap(escaped, width, continuationPrefix) : [escaped]) {
      const partRules = [...rules];
      if (wrapped) partRules.push('line-wrap');
      if (reservedMarker.test(value)) {
        value = value.replace('[', '\\[');
        partRules.push('reserved-page-marker');
      }
      if (part) {
        value = continuationPrefix + value;
        partRules.push('generated-continuation-prefix');
      }
      const evidence = part ? {} : { ...(inlineSourceRangesUtf16 && { inlineSourceRangesUtf16, transformationScope: 'source-line-before-wrap' as const }),
        ...(puaMappings ? { puaMappings, transformationScope: 'source-line-before-wrap' as const } : {}),
        ...(unmappedPuaMarkers ? { unmappedPuaMarkers, transformationScope: 'source-line-before-wrap' as const } : {}) };
      yield [value, { page, origin: 'source', mapping: 'physical-page-only', sourceLine, rules: partRules, bbox: null, ...position, ...evidence,
        ...(declarationRange && { declarationRange, transformationScope: 'source-line-before-wrap' }) }];
      part++;
    }
  }
}
