import type { ColumnMarker, DiagramOrder } from './pdf-native-column-diagrams.js';
import { diagramReading } from './pdf-native-diagrams.js';
import type { PositionedRow, ShapeRowLayout } from './pdf-native-shape-rows.js';
import { currentRecoveryMode } from '../recovery-policy.js';
import type { PdfLayout, PdfLineLocation } from './pdf-native-layout.js';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { compactPdfGlyphRuns } from './pdf-native-glyph-readings.js';
import { projectPdfLineText } from './pdf-native-line-text.js';
import { pdfSourceLineOffsets, projectedPdfGlyphs } from './pdf-native-projected-glyphs.js';
import { PDF_FIGURE_LABELS, positionedFigureRows, type PdfFigureLabel } from './pdf-native-figure-labels.js';
import type { PdfPanelLine } from './pdf-native-panels.js';
import type { PdfProjectionPolicy } from './pdf-native-policy.js';
import { decodePdfPuaFragment, pdfReadingReplacements, type PdfPuaAudit, type PuaMapping, type PuaMarker } from './pdf-native-pua.js';
import type { PdfGlyphReading } from './pdf-native-glyph-readings.js';
import { pdfLineDeclarationEvidence, pdfSourceLines, pdfWhitespaceOnly, type PdfLineDeclarationEvidence } from './pdf-native-source.js';
import type { PdfOffsetRange } from './pdf-native-source.js';
import { pdfTableCellCovers, pdfTableCellProjector, pdfTableSourceRange, renderPdfTableRow, type PdfTableRow } from './pdf-native-ruled-table.js';
import { pdfRasterRegionNote, type PdfRasterRegion } from './pdf-native-raster-regions.js';
import { charactersBySourceLine, pdfInlineStyles, renderPdfInlineStyles, type PdfInlineStyle } from './pdf-native-inline-styles.js';
import { PDF_FIGURE_END, pdfFigureStart, type PdfFigureRegion, pdfSparseTextNote, pdfVectorDiagramNote, PDF_VECTOR_NOTE_REASON, PDF_VISUAL_ONLY_MARKER, pdfVisualGraphicsNote, type PdfVisualCoverage } from './pdf-native-visual-coverage.js';
import { mathFences } from './pdf-native-math-fences.js';
import { PdfInlineGraphics } from './pdf-native-inline-graphics.js';
import { PDF_NUMBER_JOIN_RULE } from './pdf-native-line-numbers.js';
import { PDF_SCRIPT_JOIN_RULE, pdfSplitScriptJoiner, syntheticPdfSpace, unionPdfLineBounds,
  type PdfScriptLine } from './pdf-native-split-script.js';

type GeneratedReason = 'page-marker' | 'visual-only-page' | 'declared-empty-page' | 'layout-region-marker' | 'masked-raster-regions' | 'sparse-text-over-image' | 'visual-graphics-note' | typeof PDF_VECTOR_NOTE_REASON;
type FontEvidence = { puaMappings?: PuaMapping[]; unmappedPuaMarkers?: PuaMarker[]; glyphReadings?: PdfGlyphReading[] };
type SourceMapping = Omit<Partial<PdfLineLocation>, 'contentLayer'> & PdfLineDeclarationEvidence & FontEvidence & {
  page: number; origin: 'source'; mapping: 'physical-page-only'; sourceLine: number; rules: string[];
  contentLayer?: PdfLineLocation['contentLayer'] | 'hidden';
  bbox: PdfLineLocation['bbox'];
  transformationScope?: 'source-line-before-wrap';
  sourceRangeUtf16?: PdfOffsetRange;
  panel?: number;
  softHyphens?: number[];
  inlineStyles?: PdfInlineStyle[];
  mergedSourceLines?: number[];
  mergedJoiners?: string[];
  figureLabels?: PdfFigureLabel[];
  diagram?: ShapeRowLayout;
};
type TableMapping = PdfTableRow & FontEvidence & {
  page: number; origin: 'source'; mapping: 'physical-page-only'; rules: string[]; contentLayer: 'body';
  coordinateOrigin: 'TOPLEFT'; unit: 'pdf-point'; bboxScope: 'source-table-row';
  transformationScope?: 'source-table-cells';
};
type TableContinuation = Pick<TableMapping, 'page' | 'origin' | 'mapping' | 'rules' | 'contentLayer' | 'coordinateOrigin' | 'unit' | 'bboxScope' | 'bbox'>;
export type PdfLineMapping = SourceMapping | TableMapping | TableContinuation
  | ({ page: number; origin: 'generated'; reason: 'column-marker' } & ColumnMarker)
  | { page: number; origin: 'generated'; reason: GeneratedReason; contentLayer?: string; repeatedPage?: PdfLayout['repeatedPage'] }
  | { page: number; origin: 'generated'; reason: 'figure-text-start'; figure: number; composite?: true; labelSourceRange?: PdfOffsetRange; bbox: PdfiumBox; coordinateOrigin: 'TOPLEFT'; unit: 'pdf-point' }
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

function tableEvidence<T extends { sourceLine: number; sourceOffsetUtf16: number }>(byLine: ReadonlyMap<number, T[]>,
  row: PdfTableRow, offsets: readonly number[]): T[] | undefined {
  if (!byLine.size) return;
  const result: T[] = [];
  for (let line = row.sourceLineRange[0]; line < row.sourceLineRange[1]; line++) {
    for (const item of byLine.get(line) ?? []) {
      if (pdfTableCellCovers(row.cells, line, item.sourceOffsetUtf16 - offsets[line - 1]!, 1)) result.push(item);
    }
  }
  if (result.length) return result;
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

export function* projectNativePdfPage(text: string, page: number, policy: PdfProjectionPolicy, pua: PdfPuaAudit, layout?: PdfLayout,
  declarationLines?: ReadonlyMap<number, PdfOffsetRange>, declaredEmpty = false,
  table?: readonly PdfTableRow[], rasterRegions?: readonly PdfRasterRegion[],
  characters?: readonly PdfiumCharacter[], visualCoverage?: PdfVisualCoverage,
  horizontalStyleRules?: readonly PdfiumBox[], pageWidth = 0,
  figures?: readonly PdfFigureRegion[],
  wrapHyphenLines?: ReadonlySet<number>,
  symbolControlLines?: ReadonlySet<number>,
  sourceText = text, fractionRules = horizontalStyleRules ?? [], pageTop?: number, glyphReadings: readonly PdfGlyphReading[] = [],
  decoded = pdfReadingReplacements(sourceText, pua, glyphReadings)): Generator<[string, PdfLineMapping]> {
  const tableRange = table && pdfTableSourceRange(table);
  const repeatedPage = !figures?.length && !layout?.panels && layout?.repeatedPage
    && (!tableRange || layout.repeatedPage.line < tableRange[0] || layout.repeatedPage.line >= tableRange[1])
    ? layout.repeatedPage : undefined;
  yield [`[page ${page}]`, { page, origin: 'generated', reason: 'page-marker', ...(repeatedPage && { repeatedPage }) }];
  if (rasterRegions?.length) {
    const above = rasterRegions.filter(region => region.placement === 'above-text').length;
    yield [pdfRasterRegionNote(page, above, rasterRegions.length - above), { page, origin: 'generated', reason: 'masked-raster-regions' }];
  }
  if (visualCoverage?.sparseOverImagePercent !== undefined) {
    yield [pdfSparseTextNote(page, visualCoverage.sparseOverImagePercent), { page, origin: 'generated', reason: 'sparse-text-over-image' }];
  } else if (visualCoverage?.embeddedVisualCount && !rasterRegions?.length) {
    yield [pdfVisualGraphicsNote(visualCoverage.embeddedVisualCount, visualCoverage.imagePosition), { page, origin: 'generated', reason: 'visual-graphics-note' }];
  }
  if (visualCoverage?.vectorDiagramCount) {
    yield [pdfVectorDiagramNote(page, visualCoverage.vectorDiagramCount), { page, origin: 'generated', reason: PDF_VECTOR_NOTE_REASON }];
  }
  if (!pua.rawPrivateUseCharacters && pdfWhitespaceOnly(text)) {
    if (declaredEmpty) {
      yield ['[no reading text; page contains a blank text alternative]', { page, origin: 'generated', reason: 'declared-empty-page' }];
      return;
    }
    yield [PDF_VISUAL_ONLY_MARKER, { page, origin: 'generated', reason: 'visual-only-page', contentLayer: 'visual-only' }];
  }
  if (!text) return;

  const lines = pdfSourceLines(text);
  const sourceLines = sourceText === text ? lines : pdfSourceLines(sourceText);
  const lineCharacters = characters?.length ? charactersBySourceLine(sourceText, characters) : undefined;
  const sourceOffsets = pdfSourceLineOffsets(sourceText);
  const normalized = text.includes('\r');
  const mappings = bySourceLine(pua.mappings), markers = bySourceLine(pua.unmappedMarkers);
  const glyphFindings = bySourceLine(glyphReadings);
  const panels = table ? undefined : layout?.panels;
  const extras = currentRecoveryMode() === 'heuristic' && layout && !panels && !table
    ? { rasterRegions, imageObjects: layout.imageObjects, horizontalStyleRules } : undefined;
  const fences = mathFences(layout?.shapes?.parentheses, characters);
  const graphics = pageTop !== undefined && (layout?.smallContours?.length || extras?.rasterRegions?.length || extras?.imageObjects?.length)
    ? new PdfInlineGraphics(layout?.smallContours ?? [], pageTop, extras) : undefined;
  let ordered: DiagramOrder | undefined = layout?.order;
  const sourceAt = (ordinal: number) => {
    const item = ordered?.[ordinal];
    return typeof item === 'number' ? item : item ? 0 : ordinal + 1;
  };
  const scriptLine = (line: number): PdfScriptLine | undefined => {
    const location = layout?.lines.get(line);
    const glyphs = lineCharacters?.get(line);
    const input = lines[line - 1]!;
    if (line === repeatedPage?.line || !location?.bbox || location.contentLayer !== 'body' || location.inlineSourceRangesUtf16
      || location.layoutEvidence === 'aligned-scoring-form' || location.layoutEvidence === 'aligned-form-label'
      || location.layoutEvidence === 'aligned-numbered-list'
      || tableRange && line >= tableRange[0] && line < tableRange[1]
      || symbolControlLines?.has(line)
      || mappings.has(line) || markers.has(line) || glyphFindings.has(line) || !glyphs || glyphs.map(glyph => glyph.text).join('') !== input) return;
    return { text: input, bbox: location.bbox, glyphs };
  };
  function* labelRows(rows: PositionedRow[]): Generator<[string, PdfLineMapping]> {
    for (const row of rows) {
      const hidden = !!row.layout && row.glyphs.every(g => g.generated || !g.text.trim() || g.blankPaint);
      const sources = [...new Set(row.labels.flatMap(label => label.spans.map(span => span[0])))];
      const declaration = pdfLineDeclarationEvidence(declarationLines, sources);
      const styles = pdfInlineStyles(row.text, row.glyphs, row.layout ? [] : horizontalStyleRules ?? [], pageWidth, pageTop, undefined, undefined, fences);
      const styled = renderPdfInlineStyles(row.text, styles);
      const rules = [PDF_FIGURE_LABELS];
      if (normalized) rules.push('normalize-newlines');
      if (declaration) rules.push('source-declared-text');
      if (styles.length) rules.push('inline-style-annotation');
      if (styled.sourceEscaped) rules.push('reserved-inline-style-marker');
      for (const part of projectPdfLineText(styled.text, policy, false)) {
        yield [part.value, { page, origin: 'source', mapping: 'physical-page-only', sourceLine: sources[0]!,
          rules: rules.concat(part.rules), contentLayer: hidden ? 'hidden' : 'body', bbox: row.bbox, coordinateOrigin: 'TOPLEFT',
          unit: 'pdf-point', bboxScope: 'source-figure-labels', transformationScope: 'source-line-before-wrap',
          ...declaration, ...(!part.continued && { figureLabels: row.labels, ...(row.layout && { diagram: row.layout }), ...(styles.length && { inlineStyles: styles }) }) }];
      }
    }
  }
  if (layout && !figures?.length) ordered = diagramReading(layout, scriptLine, policy.lineWidth, tableRange, repeatedPage?.line, fractionRules, pageTop) ?? ordered;
  let current = 'body';
  let currentPanel: number | undefined;
  let figure = 0;
  for (let ordinal = 0; ordinal < (panels?.lines.length ?? ordered?.length ?? lines.length); ordinal++) {
    const diagram = ordered?.[ordinal];
    if (!panels && diagram && typeof diagram !== 'number') {
      if (Array.isArray(diagram)) yield* labelRows(diagram);
      else yield ['[' + diagram.column + ' column]', { page, origin: 'generated', reason: 'column-marker', ...diagram }];
      continue;
    }
    const fragment = panels?.lines[ordinal];
    const sourceLine = fragment?.sourceLine ?? sourceAt(ordinal);
    if (sourceLine === repeatedPage?.line) continue;
    const rawLine = lines[sourceLine - 1]!;
    const lineLocation = layout?.lines.get(sourceLine);
    const location: PdfLineLocation | undefined = fragment ? { contentLayer: fragment.panel === undefined ? 'page-margin' : 'body', bbox: fragment.bbox,
      coordinateOrigin: 'TOPLEFT', unit: 'pdf-point', bboxScope: 'source-native-line-fragment', layoutEvidence: 'framed-panel-glyph-position',
      inlineSourceRangesUtf16: lineLocation?.inlineSourceRangesUtf16 } : lineLocation;
    let { inlineSourceRangesUtf16, ...position } = location ?? {};
    const line = inlineSourceRangesUtf16?.map(([start, end]) => decodePdfPuaFragment(sourceLines[sourceLine - 1]!.slice(start, end),
      sourceOffsets[sourceLine - 1]! + start, decoded)).join('')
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
      const projectCell = pdfTableCellProjector(sourceOffsets, decoded);
      for (const row of table) {
        const rules = ['ruled-table-row'];
        const puaMappings = tableEvidence(mappings, row, sourceOffsets);
        const unmappedPuaMarkers = tableEvidence(markers, row, sourceOffsets);
        const glyphEvidence = tableEvidence(glyphFindings, row, sourceOffsets);
        if (puaMappings) rules.push('font-pua-decode');
        if (unmappedPuaMarkers) rules.push('font-pua-marker');
        if (glyphEvidence) rules.push('font-glyph-evidence');
        for (const part of projectPdfLineText(renderPdfTableRow(row, sourceLines, projectCell), policy, false)) {
          const at: TableContinuation = { page, origin: 'source', mapping: 'physical-page-only', rules: rules.concat(part.rules),
            contentLayer: 'body', coordinateOrigin: 'TOPLEFT', unit: 'pdf-point', bboxScope: 'source-table-row', bbox: row.bbox };
          yield [part.value, part.continued ? at : { ...at, ...row,
            ...(puaMappings && { puaMappings }), ...(unmappedPuaMarkers && { unmappedPuaMarkers }),
            ...(glyphEvidence && { glyphReadings: glyphEvidence }), ...(rules.length > 1 && { transformationScope: 'source-table-cells' as const }) }];
        }
      }
      ordinal += tableRange[1] - sourceLine - 1;
      continue;
    }
    const framed = figures?.[figure];
    if (framed?.start === ordinal) {
      const rows = framed.composite && layout && positionedFigureRows(layout.order.slice(ordinal, framed.end + 1), scriptLine, fractionRules);
      yield [pdfFigureStart(page), { page, origin: 'generated', reason: 'figure-text-start',
        figure: figure + 1, ...(framed.composite && { composite: true }),
        ...(rows && { labelSourceRange: [sourceLine, sourceAt(framed.end) + 1] as PdfOffsetRange }),
        bbox: framed.bbox, coordinateOrigin: 'TOPLEFT', unit: 'pdf-point' }];
      if (rows) {
        yield* labelRows(rows);
        ordinal = framed.end;
        yield [PDF_FIGURE_END, { page, origin: 'generated', reason: 'figure-text-end', figure: ++figure }];
        continue;
      }
    }
    const puaMappings = fragmentEvidence(mappings.get(sourceLine), fragment), unmappedPuaMarkers = fragmentEvidence(markers.get(sourceLine), fragment);
    const glyphEvidence = fragmentEvidence(glyphFindings.get(sourceLine), fragment);
    const rules: string[] = [];
    if (fragment) rules.push('framed-panel-fragment');
    const symbolControlDecoded = Boolean(symbolControlLines?.has(sourceLine));
    if (symbolControlDecoded) rules.push('symbol-control-byte-decode');
    if (inlineSourceRangesUtf16) rules.push('horizontal-glyph-order');
    if (normalized) rules.push('normalize-newlines');
    if (puaMappings) rules.push('font-pua-decode');
    if (unmappedPuaMarkers) rules.push('font-pua-marker');
    if (glyphEvidence) rules.push('font-glyph-evidence');
    let joined = !panels && (!framed || ordinal < framed.start) ? scriptLine(sourceLine) : undefined;
    const printed = layout?.printedRows?.get(sourceLine);
    const mergedSourceLines = [sourceLine], mergedJoiners: string[] = [];
    while (joined && ordinal + 1 < (ordered?.length ?? lines.length) && (!framed || ordinal + 1 < framed.start)) {
      const successor = sourceAt(ordinal + 1);
      if (!successor) break;
      if (printed ? successor !== printed.content
        : successor !== mergedSourceLines.at(-1)! + 1 || location?.layoutEvidence === 'printed-line-number-column') break;
      const right = scriptLine(successor);
      if (right && (right.glyphs.some(g => g.blankPaint) || joined.glyphs.some(g => g.blankPaint))) break;
      const joiner = right && (printed?.gap ?? pdfSplitScriptJoiner(joined, right, fractionRules));
      if (!right || joiner === undefined) break;
      joined = { text: joined.text + joiner + right.text,
        bbox: unionPdfLineBounds(joined.bbox, right.bbox),
        glyphs: joined.glyphs.concat(Array.from({ length: joiner.length }, syntheticPdfSpace), right.glyphs) };
      mergedSourceLines.push(successor);
      mergedJoiners.push(joiner);
      ordinal++;
    }
    if (mergedJoiners.length) {
      position = { ...position, bbox: joined!.bbox, bboxScope: 'source-native-line-union' };
      rules.push(printed ? PDF_NUMBER_JOIN_RULE : PDF_SCRIPT_JOIN_RULE);
    }
    const declarationEvidence = pdfLineDeclarationEvidence(declarationLines, mergedSourceLines);
    if (declarationEvidence) rules.push('source-declared-text');
    if (mergedSourceLines.some(number => wrapHyphenLines?.has(number))) rules.push('pdfium-wrap-hyphen');
    const input = joined?.text ?? line;
    const glyphs = symbolControlDecoded ? undefined : projectedPdfGlyphs(joined?.glyphs ?? lineCharacters?.get(sourceLine),
      sourceOffsets[sourceLine - 1]!, input, input, decoded, fragment?.sourceRangeUtf16, inlineSourceRangesUtf16);
    const invisibleText = !visualCoverage?.scannedTextLayer && Boolean(glyphs?.length) && (() => {
      let visibleCount = 0, invisibleCount = 0;
      for (const glyph of glyphs!) {
        if (glyph.generated || !glyph.text.trim()) continue;
        if (glyph.blankPaint || glyph.textRenderMode === 3 || glyph.textRenderMode === 7) invisibleCount++;
        else visibleCount++;
      }
      return invisibleCount > 0 && visibleCount === 0;
    })();
    const inlineStyles = pdfInlineStyles(input, glyphs, horizontalStyleRules ?? [], pageWidth, pageTop, graphics, mergedSourceLines, fences);
    const styled = renderPdfInlineStyles(input, inlineStyles, lineHyphens(glyphs));
    if (inlineStyles.length) rules.push('inline-style-annotation');
    if (styled.sourceEscaped) rules.push('reserved-inline-style-marker');
    const grouped = panels || inlineSourceRangesUtf16 || symbolControlDecoded ? styled.text
      : compactPdfGlyphRuns(styled.text, glyphEvidence, policy.pdfGlyphRunMin);
    if (grouped !== styled.text) rules.push('group-unresolved-font-codes');
    for (const part of projectPdfLineText(grouped, policy, Boolean(panels))) {
      const partHyphens = grouped === styled.text && !part.continued && styled.offsets.length && !part.rules.includes('expand-tabs')
        && !part.rules.includes('visible-control-escape') && !part.rules.includes('line-wrap')
        && !part.rules.includes('reserved-page-marker') && !part.rules.includes('reserved-panel-marker')
        ? styled.offsets.filter(offset => pdfSoftHyphenGlyph.test(part.value[offset] ?? ''))
        : undefined;
      const evidence = part.continued ? {} : { ...(inlineSourceRangesUtf16 && { inlineSourceRangesUtf16, transformationScope: 'source-line-before-wrap' as const }),
        ...(puaMappings ? { puaMappings, transformationScope: 'source-line-before-wrap' as const } : {}),
        ...(unmappedPuaMarkers ? { unmappedPuaMarkers, transformationScope: 'source-line-before-wrap' as const } : {}),
        ...(glyphEvidence ? { glyphReadings: glyphEvidence, transformationScope: 'source-line-before-wrap' as const } : {}),
        ...(inlineStyles.length ? { inlineStyles, transformationScope: 'source-line-before-wrap' as const } : {}),
        ...(mergedJoiners.length ? { mergedSourceLines, mergedJoiners, transformationScope: 'source-line-before-wrap' as const } : {}) };
      yield [part.value, { page, origin: 'source', mapping: 'physical-page-only', sourceLine, rules: rules.concat(part.rules), bbox: null, ...position, ...evidence,
        ...(invisibleText && !mergedJoiners.length ? { contentLayer: 'hidden' as const } : {}),
        ...(fragment && { sourceRangeUtf16: fragment.sourceRangeUtf16, panel: fragment.panel }),
        ...(partHyphens?.length ? { softHyphens: partHyphens } : {}),
        ...(declarationEvidence && { ...declarationEvidence, transformationScope: 'source-line-before-wrap' }) }];
    }
    if (framed?.end === ordinal) {
      yield [PDF_FIGURE_END, { page, origin: 'generated', reason: 'figure-text-end', figure: ++figure }];
    }
  }
}
