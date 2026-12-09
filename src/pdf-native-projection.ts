import type { PdfLayout, PdfLineLocation } from './pdf-native-layout.js';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { projectPdfLineText } from './pdf-native-line-text.js';
import type { PdfPanelLine } from './pdf-native-panels.js';
import type { PdfProjectionPolicy } from './pdf-native-policy.js';
import { decodePdfPuaFragment, type PdfPuaAudit, type PuaMapping, type PuaMarker } from './pdf-native-pua.js';
import { pdfSourceLines, pdfWhitespaceOnly } from './pdf-native-source.js';
import type { PdfOffsetRange } from './pdf-native-source.js';
import { pdfTableSourceRange, renderPdfTableRow, type PdfTableRow } from './pdf-native-ruled-table.js';
import { pdfRasterRegionNote, type PdfRasterRegion } from './pdf-native-raster-regions.js';
import { charactersBySourceLine, pdfInlineStyles, renderPdfInlineStyles, type PdfInlineStyle } from './pdf-native-inline-styles.js';
import { pdfSparseTextNote, pdfVisualGraphicsNote, type PdfVisualCoverage } from './pdf-native-visual-coverage.js';
import { normalizeNonHyphenPdfSoftHyphens, normalizeUnicodeCjkText } from './unicode-text.js';

type GeneratedReason = 'page-marker' | 'visual-only-page' | 'declared-empty-page' | 'layout-region-marker' | 'masked-raster-regions' | 'sparse-text-over-image' | 'visual-graphics-note';
type SourceMapping = Partial<PdfLineLocation> & {
  page: number; origin: 'source'; mapping: 'physical-page-only'; sourceLine: number; rules: string[];
  bbox: PdfLineLocation['bbox']; puaMappings?: PuaMapping[]; unmappedPuaMarkers?: PuaMarker[];
  transformationScope?: 'source-line-before-wrap';
  declarationRange?: PdfOffsetRange;
  sourceRangeUtf16?: PdfOffsetRange;
  panel?: number;
  softHyphens?: number[];
  inlineStyles?: PdfInlineStyle[];
};
type TableMapping = PdfTableRow & {
  page: number; origin: 'source'; mapping: 'physical-page-only'; rules: ['ruled-table-row']; contentLayer: 'body';
  coordinateOrigin: 'TOPLEFT'; unit: 'pdf-point'; bboxScope: 'source-table-row';
};
export type PdfLineMapping = SourceMapping | TableMapping
  | { page: number; origin: 'generated'; reason: GeneratedReason; contentLayer?: string }
  | { page: number; origin: 'generated'; reason: 'figure-text-start'; figure: number; bbox: PdfiumBox; coordinateOrigin: 'TOPLEFT'; unit: 'pdf-point' }
  | { page: number; origin: 'generated'; reason: 'figure-text-end'; figure: number }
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

export const pdfSoftHyphenGlyph = /^[-\u00ad\u2010]$/u;

function lineHyphens(characters: readonly PdfiumCharacter[] | undefined): number[] {
  const offsets: number[] = [];
  let offset = 0;
  for (const character of characters ?? []) {
    if (character.isHyphen && pdfSoftHyphenGlyph.test(character.text)) offsets.push(offset);
    offset += character.text.length;
  }
  return offsets;
}

function fragmentCharacters(characters: readonly PdfiumCharacter[] | undefined, range: PdfOffsetRange | undefined) {
  if (!characters || !range) return characters;
  let offset = 0;
  return characters.filter(character => {
    const start = offset;
    offset += character.text.length;
    return start >= range[0] && offset <= range[1];
  });
}

export function* projectNativePdfPage(text: string, page: number, policy: PdfProjectionPolicy, pua: PdfPuaAudit, layout?: PdfLayout,
  declarationLines?: ReadonlyMap<number, PdfOffsetRange>, declaredEmpty = false,
  table?: readonly PdfTableRow[], rasterRegions?: readonly PdfRasterRegion[],
  characters?: readonly PdfiumCharacter[], visualCoverage?: PdfVisualCoverage,
  horizontalStyleRules?: readonly PdfiumBox[], pageWidth = 0,
  figures?: readonly { bbox: PdfiumBox; start: number; end: number }[],
  wrapHyphenLines?: ReadonlySet<number>,
  symbolControlLines?: ReadonlySet<number>): Generator<[string, PdfLineMapping]> {
  yield [`[page ${page}]`, { page, origin: 'generated', reason: 'page-marker' }];
  if (rasterRegions?.length) {
    const above = rasterRegions.filter(region => region.placement === 'above-text').length;
    yield [pdfRasterRegionNote(page, above, rasterRegions.length - above), { page, origin: 'generated', reason: 'masked-raster-regions' }];
  }
  if (visualCoverage?.sparseOverImagePercent !== undefined) {
    yield [pdfSparseTextNote(page, visualCoverage.sparseOverImagePercent), { page, origin: 'generated', reason: 'sparse-text-over-image' }];
  } else if (visualCoverage?.embeddedVisualCount && !rasterRegions?.length) {
    yield [pdfVisualGraphicsNote(page, visualCoverage.embeddedVisualCount), { page, origin: 'generated', reason: 'visual-graphics-note' }];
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
  const lineCharacters = characters?.length ? charactersBySourceLine(text, characters) : undefined;
  const normalized = text.includes('\r');
  const mappings = bySourceLine(pua.mappings), markers = bySourceLine(pua.unmappedMarkers);
  const tableRange = table && pdfTableSourceRange(table);
  const panels = table ? undefined : layout?.panels;
  const decoded = new Map(panels ? pua.mappings.map(mapping => [mapping.sourceOffsetUtf16, mapping.decoded]) : []);
  let current = 'body';
  let currentPanel: number | undefined;
  let figure = 0;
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
    const framed = figures?.[figure];
    if (framed?.start === ordinal) {
      yield [`[figure ${figure + 1} text]`, { page, origin: 'generated', reason: 'figure-text-start',
        figure: figure + 1, bbox: framed.bbox, coordinateOrigin: 'TOPLEFT', unit: 'pdf-point' }];
    }
    const puaMappings = fragmentEvidence(mappings.get(sourceLine), fragment), unmappedPuaMarkers = fragmentEvidence(markers.get(sourceLine), fragment);
    const rules: string[] = [];
    if (fragment) rules.push('framed-panel-fragment');
    const declarationRange = declarationLines?.get(sourceLine);
    if (declarationRange) rules.push('source-declared-text');
    if (wrapHyphenLines?.has(sourceLine)) rules.push('pdfium-wrap-hyphen');
    const symbolControlDecoded = Boolean(symbolControlLines?.has(sourceLine));
    if (symbolControlDecoded) rules.push('symbol-control-byte-decode');
    if (inlineSourceRangesUtf16) rules.push('horizontal-glyph-order');
    if (normalized) rules.push('normalize-newlines');
    if (puaMappings) rules.push('font-pua-decode');
    if (unmappedPuaMarkers) rules.push('font-pua-marker');
    let projectedLine = line;
    let textNormalized = false;
    if (!panels) {
      const cjkNorm = normalizeUnicodeCjkText(projectedLine);
      if (cjkNorm.changed) {
        projectedLine = cjkNorm.text;
        textNormalized = true;
        rules.push('unicode-cjk-normalize');
      }
      const softNorm = normalizeNonHyphenPdfSoftHyphens(projectedLine);
      if (softNorm.changed) {
        projectedLine = softNorm.text;
        textNormalized = true;
        rules.push('contextual-soft-hyphen');
      }
    }
    const glyphs = !inlineSourceRangesUtf16 && !puaMappings && !unmappedPuaMarkers && !symbolControlDecoded && !textNormalized
      ? fragmentCharacters(lineCharacters?.get(sourceLine), fragment?.sourceRangeUtf16)
      : undefined;
    const inlineStyles = pdfInlineStyles(projectedLine, glyphs, horizontalStyleRules ?? [], pageWidth);
    const styled = renderPdfInlineStyles(projectedLine, inlineStyles, lineHyphens(glyphs));
    if (inlineStyles.length) rules.push('inline-style-annotation');
    if (styled.sourceEscaped) rules.push('reserved-inline-style-marker');
    for (const part of projectPdfLineText(styled.text, policy, Boolean(panels))) {
      const partHyphens = !part.continued && styled.offsets.length && !part.rules.includes('expand-tabs')
        && !part.rules.includes('visible-control-escape') && !part.rules.includes('line-wrap')
        && !part.rules.includes('reserved-page-marker') && !part.rules.includes('reserved-panel-marker')
        ? styled.offsets.filter(offset => pdfSoftHyphenGlyph.test(part.value[offset] ?? ''))
        : undefined;
      const evidence = part.continued ? {} : { ...(inlineSourceRangesUtf16 && { inlineSourceRangesUtf16, transformationScope: 'source-line-before-wrap' as const }),
        ...(puaMappings ? { puaMappings, transformationScope: 'source-line-before-wrap' as const } : {}),
        ...(unmappedPuaMarkers ? { unmappedPuaMarkers, transformationScope: 'source-line-before-wrap' as const } : {}),
        ...(inlineStyles.length ? { inlineStyles, transformationScope: 'source-line-before-wrap' as const } : {}) };
      yield [part.value, { page, origin: 'source', mapping: 'physical-page-only', sourceLine, rules: rules.concat(part.rules), bbox: null, ...position, ...evidence,
        ...(fragment && { sourceRangeUtf16: fragment.sourceRangeUtf16, panel: fragment.panel }),
        ...(partHyphens?.length ? { softHyphens: partHyphens } : {}),
        ...(declarationRange && { declarationRange, transformationScope: 'source-line-before-wrap' }) }];
    }
    if (framed?.end === ordinal) {
      yield ['[end figure text]', { page, origin: 'generated', reason: 'figure-text-end', figure: ++figure }];
    }
  }
}
