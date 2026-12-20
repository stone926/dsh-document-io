import type { PdfiumImageObject, PdfiumPage } from './pdfium-engine.js';
import { currentRecoveryMode } from '../recovery-policy.js';
import { printedLineOrder, type NumberedRow } from './pdf-native-line-numbers.js';
import { detachedFormOrder, heuristicTwoColumnOrder, horizontalFlowOrder, isHorizontal, numberedFlowOrder, scoringFormOrder } from './pdf-native-flow-order.js';
import { chineseInlineOrder, type InlineSourceRanges } from './pdf-native-inline-order.js';
import { pdfPanelReading, type PdfPanelReading } from './pdf-native-panels.js';
import { isPdfWhitespace, type PdfOffsetRange } from './pdf-native-source.js';

const MAX_LAYOUT_LINES = 200_000;
const NOTES = /^\s*(?:收稿日期|作者简介|基金项目|通讯作者|Received\s*:|Accepted\s*:)/iu;
const DOI = /^\s*DOI\s*:/iu;
const PAGE_NUMBER = /^\s*(?:第\s*)?\d{1,4}(?:\s*页)?\s*$/u;

type Bounds = NonNullable<PdfiumPage['characters'][number]['bbox']>;
type Layer = 'body' | 'page-note' | 'page-metadata' | 'page-margin';
interface SourceLine {
  text: string; sourceLine: number; bbox?: Bounds; fontSize: number; contentLayer: Layer; layoutEvidence?: string;
  baseline?: { low: number; high: number }; incompleteGeometry?: boolean; figureFrame?: Bounds;
}
export interface PdfLineLocation {
  bbox: Bounds | null; contentLayer: Layer; coordinateOrigin?: 'TOPLEFT'; unit?: 'pdf-point';
  bboxScope?: 'source-native-line' | 'source-native-line-fragment' | 'source-native-line-union' | 'source-figure-labels'; layoutEvidence?: string;
  inlineSourceRangesUtf16?: InlineSourceRanges;
}
export interface PdfLayout {
  order: number[];
  lines: Map<number, PdfLineLocation>;
  panels?: PdfPanelReading;
  printedRows?: ReadonlyMap<number, NumberedRow>;
  smallContours?: Bounds[];
  imageObjects?: PdfiumImageObject[];
  shapes?: PdfiumPage['shapes'];
  vectorRegions?: Bounds[];
  pageSize?: { width: number; height: number };
  repeatedPage?: { line: number; box: Bounds };
  figureFrames?: ReadonlyMap<number, Bounds>;
}
export interface PdfLayoutAudit { order: string; gutter?: [number, number]; admitted: boolean; separatedLines?: number; tableRows?: number; panelCount?: number; boundary: string; reason?: string }

function withBounds(line: SourceLine, bounds: Bounds, size: number) {
  const bbox = line.bbox;
  line.bbox = bbox ? [Math.min(bbox[0], bounds[0]), Math.min(bbox[1], bounds[1]), Math.max(bbox[2], bounds[2]), Math.max(bbox[3], bounds[3])] : bounds;
  if (Number.isFinite(size) && size > line.fontSize) line.fontSize = size;
}

function hasBounds(line: SourceLine): line is SourceLine & { bbox: Bounds } {
  return line.bbox !== undefined;
}

// A long horizontal separator can isolate one heading on a landscape
// handout even when the PDF producer painted it after the body.
function topHeading(page: PdfiumPage, lines: (SourceLine & { bbox: Bounds })[]) {
  const heading = lines[0], next = lines[1];
  if (!heading || !next || page.width <= page.height || !isHorizontal(heading) || !page.shapes || page.shapes.overflow
    || heading.bbox[3] >= page.height * .18 || heading.bbox[3] >= next.bbox[1] || heading.fontSize < next.fontSize
    || !/\p{L}/u.test(heading.text)) return;
  const separator = page.shapes.lines.some(({ from, to, white, blockArrow, dashed }) =>
    !white && !blockArrow && !dashed && Math.abs(from[1] - to[1]) < .1 && from[1] > heading.bbox[3]
    && from[1] < next.bbox[1] && Math.abs(from[0] - to[0]) > .7 * page.width
    && Math.min(from[0], to[0]) <= heading.bbox[0] && Math.max(from[0], to[0]) >= heading.bbox[2]);
  if (separator) return heading;
}

export function layoutNativePdfPage(page: PdfiumPage, sourceLines: string[], characters: PdfiumPage['characters'] | undefined,
  declarationLines?: ReadonlyMap<number, PdfOffsetRange>, pageNumber?: number): { layout?: PdfLayout; audit: PdfLayoutAudit } {
  const fallback = (reason: string): { audit: PdfLayoutAudit } => ({ audit: { order: 'native-source-lines', admitted: false, reason,
    boundary: 'Native content order retained; page furniture, columns and figure/caption relationships are unverified.' } });
  if (page.rotation) return fallback('rotated-page-geometry-unverified');
  if (!characters) return fallback('character-text-does-not-exactly-match-native-text');
  if (sourceLines.length > MAX_LAYOUT_LINES) return fallback('layout-line-budget');
  if (!Number.isFinite(page.width) || !Number.isFinite(page.height) || page.width <= 0 || page.height <= 0) return fallback('page-bounds-unavailable');

  const lines: SourceLine[] = sourceLines.map((text, index) => ({ text, sourceLine: index + 1, fontSize: 0, contentLayer: 'body' }));
  const positionedLines = sourceLines.map(text => /\p{Script=Han}/u.test(text) || pageNumber && text === String(pageNumber) ? [] as typeof page.characters : undefined);
  let lineIndex = 0, previousCr = false;
  for (const character of characters) {
    for (const scalar of character.text) {
      if (scalar === '\r' || scalar === '\n' && !previousCr) lineIndex++;
      previousCr = scalar === '\r';
      if (scalar !== '\r' && scalar !== '\n') positionedLines[lineIndex]?.push(character);
      if (!character.generated && !isPdfWhitespace(scalar)) {
        const line = lines[lineIndex]!, bounds = character.bbox, baseline = character.horizontalBaseline;
        if (!line.bbox) line.figureFrame = character.figureFrame;
        else if (line.figureFrame !== character.figureFrame) line.figureFrame = undefined;
        if (bounds?.every(Number.isFinite) && bounds[0] <= bounds[2] && bounds[1] <= bounds[3]) {
          withBounds(line, bounds, character.fontSize ?? 0);
        } else line.incompleteGeometry = true;
        if (baseline === undefined || !Number.isFinite(baseline)) line.incompleteGeometry = true;
        else if (!line.baseline) line.baseline = { low: baseline, high: baseline };
        else {
          line.baseline.low = Math.min(line.baseline.low, baseline);
          line.baseline.high = Math.max(line.baseline.high, baseline);
        }
      }
    }
  }
  const positioned = lines.filter(hasBounds).sort((left, right) => left.bbox[1] - right.bbox[1] || left.bbox[0] - right.bbox[0]);
  const notes: typeof positioned = [];
  for (const line of positioned) {
    const [left, top, right, bottom] = line.bbox;
    if (bottom <= page.height * .15 && DOI.test(line.text)) {
      line.contentLayer = 'page-metadata';
      line.layoutEvidence = 'explicit-doi-label-and-upper-margin';
    } else if (top >= page.height * .8) {
      const evidence = NOTES.test(line.text) ? 'explicit-metadata-label-and-lower-margin'
        : line.fontSize > 0 && notes.slice(-16).some(note => top - note.bbox[3] >= 0 && top - note.bbox[3] <= Math.max(3, note.fontSize)
          && Math.abs(line.fontSize - note.fontSize) < .2 && left < note.bbox[2] && right > note.bbox[0])
          ? 'adjacent-lower-margin-metadata-continuation' : undefined;
      if (evidence) {
        line.contentLayer = 'page-note';
        line.layoutEvidence = evidence;
        notes.push(line);
      }
    }
  }
  let panels = pdfPanelReading(page, sourceLines, characters, declarationLines);
  const heuristic = currentRecoveryMode() === 'heuristic' && !panels;
  const footer = positioned.at(-1);
  if (heuristic && footer && footer.contentLayer === 'body' && isHorizontal(footer) && PAGE_NUMBER.test(footer.text)) {
    const [left, top, right] = footer.bbox;
    if (top >= page.height * .9 && right - left < page.width * .12 && (right <= page.width * .2 || left >= page.width * .8)
      && positioned.every(other => other === footer || other.bbox[3] <= top)) {
      footer.contentLayer = 'page-margin';
      footer.layoutEvidence = 'isolated-corner-page-number';
    }
  }
  const body = lines.filter(line => line.contentLayer === 'body');
  const separated = lines.filter(line => line.contentLayer !== 'body');
  const positionedBody = positioned.filter(line => line.contentLayer === 'body');
  const flow = horizontalFlowOrder(body, positionedBody);
  const numbered = flow ? undefined : numberedFlowOrder(body, positionedBody, line => positionedLines[line - 1]);
  const printed = flow || numbered ? undefined : printedLineOrder(body, positionedBody, page.text, characters);
  const scoring = flow || numbered || printed ? undefined : scoringFormOrder(body, positionedBody, page.strokedHorizontalRules);
  const form = flow || numbered || printed || scoring ? undefined : detachedFormOrder(body, positionedBody);
  const columns = !heuristic || flow || numbered || printed || scoring || form
    ? undefined : heuristicTwoColumnOrder(body, positionedBody, page.width, page.height);
  if (flow) for (const line of flow) line.layoutEvidence = 'single-horizontal-flow';
  if (numbered) for (const line of numbered) line.layoutEvidence = 'aligned-numbered-list';
  if (printed) for (const line of printed.ordered) if (printed.marked.has(line.sourceLine)) line.layoutEvidence = 'printed-line-number-column';
  if (scoring) for (const line of scoring.form) line.layoutEvidence = 'aligned-scoring-form';
  if (form) for (const line of form.moved) line.layoutEvidence = 'aligned-form-label';
  if (columns) for (const line of columns.ordered) line.layoutEvidence = 'two-column-gutter';
  const ordered = (flow ?? numbered ?? printed?.ordered ?? scoring?.ordered ?? form?.ordered ?? columns?.ordered ?? body).concat(separated);
  const heading = !panels && !printed && !form && !scoring && !columns && ordered.length === positioned.length
    ? topHeading(page, positionedBody) : undefined;
  let repeatedPage: PdfLayout['repeatedPage'];
  if (heading) {
    ordered.splice(ordered.indexOf(heading), 1);
    ordered.unshift(heading);
    heading.layoutEvidence = 'title-above-divider';
    const lead = positionedBody[1], after = positionedBody[2];
    if (lead && after && isHorizontal(lead) && /^[•●⚫▪■] +\p{L}/u.test(lead.text) && lead.text.length <= 80
      && lead.fontSize <= heading.fontSize && lead.fontSize >= .62 * heading.fontSize
      && Math.abs(lead.bbox[0] - heading.bbox[0]) < lead.fontSize
      && lead.bbox[1] - heading.bbox[3] < lead.fontSize * 2 && lead.bbox[3] < after.bbox[1] - lead.fontSize * .25) {
      ordered.splice(ordered.indexOf(lead), 1);
      ordered.splice(1, 0, lead);
      lead.layoutEvidence = 'lead-below-title-divider';
    }
    if (footer && footer !== heading && pageNumber && footer.contentLayer === 'body' && isHorizontal(footer)
      && footer.text === String(pageNumber) && footer.bbox[1] >= .92 * page.height && footer.fontSize < .65 * heading.fontSize
      && (footer.bbox[0] > .86 * page.width || footer.bbox[2] < .14 * page.width)
      && positioned.every(line => line === footer || line.bbox[3] < footer.bbox[1] - footer.fontSize
        || line.bbox[3] < footer.bbox[1] && (line.bbox[2] < footer.bbox[0] - .2 * page.width || line.bbox[0] > footer.bbox[2] + .2 * page.width))
      && positionedLines[footer.sourceLine - 1]?.every(c => !c.generated && !c.unicodeMapError && !c.glyphFinding
        && c.textRenderMode !== 3 && c.textRenderMode !== 7)) {
      repeatedPage = { line: footer.sourceLine, box: footer.bbox };
    }
  }
  const locations = new Map<number, PdfLineLocation>();
  const figureFrames = new Map<number, Bounds>();
  for (const { sourceLine, bbox, contentLayer, layoutEvidence, figureFrame, incompleteGeometry } of ordered) {
    if (figureFrame && !incompleteGeometry && contentLayer === 'body') figureFrames.set(sourceLine, figureFrame);
    const glyphs = positionedLines[sourceLine - 1];
    const inlineOrder = glyphs && /\p{Script=Han}/u.test(sourceLines[sourceLine - 1]!) ? chineseInlineOrder(sourceLines[sourceLine - 1]!, glyphs) : undefined;
    locations.set(sourceLine, { bbox: bbox ?? null, contentLayer,
      ...(bbox ? { coordinateOrigin: 'TOPLEFT', unit: 'pdf-point', bboxScope: 'source-native-line' } : {}),
      ...(layoutEvidence ? { layoutEvidence } : {}), ...(inlineOrder && { inlineSourceRangesUtf16: inlineOrder }) });
  }
  if (panels) {
    const covered = new Set<number>(), intact = new Set<number>();
    for (const { sourceLine, sourceRangeUtf16: [start, end] } of panels.lines) {
      covered.add(sourceLine);
      if (start === 0 && end === sourceLines[sourceLine - 1]!.length) intact.add(sourceLine);
    }
    if ([...(declarationLines?.keys() ?? [])].some(line => !covered.has(line))
      || [...locations].some(([line, location]) => location.inlineSourceRangesUtf16 && !intact.has(line))) panels = undefined;
  }
  const layout = {
    order: ordered.map(line => line.sourceLine),
    lines: locations, repeatedPage,
    panels,
    figureFrames,
    smallContours: page.smallContours,
    imageObjects: page.imageObjects, shapes: page.shapes, pageSize: { width: page.width, height: page.height },
    ...(!panels && printed && { printedRows: printed.pairs }),
  };
  if (panels) return { layout,
    audit: { order: 'framed-panels-row-major', admitted: true, panelCount: panels.frames.length,
      boundary: 'Independent drawn frames establish panel reading order. Glyph positions separate native line fragments. Repeated footers follow the content of their panel.' } };
  return { layout,
    audit: { order: heading ? 'title-above-divider' : flow ? 'horizontal-flow-then-marginal-lines' : numbered ? 'numbered-list-then-marginal-lines'
      : printed ? 'printed-line-numbers-in-vertical-order' : scoring ? 'body-and-aligned-scoring-form' : form ? 'body-and-aligned-form-labels'
        : columns ? 'two-column-gutter-flow' : 'native-body-then-marginal-lines', admitted: true, separatedLines: separated.length,
      ...(columns && { gutter: columns.gutter }),
      boundary: `${heading ? 'An isolated title precedes the content below the divider.' : flow ? 'A single horizontal flow follows vertical row order.' : numbered ? 'Aligned list numbers and labels follow vertical row order.'
        : printed ? 'Consecutive monospaced line numbers and code follow shared baselines. Spaces reflect measured columns where available.'
        : scoring ? 'An isolated score form with sequential rows and score rules follows the adjacent main text.'
          : form ? 'Detached prompt labels precede the aligned prose. Fill-in fields follow their baseline partner.'
          : columns ? 'Two columns separated by an uncrossed vertical gutter follow column-major order.'
          : 'Body lines retain native order.'} Horizontal Chinese runs with a shared baseline and unambiguous positions follow their glyph coordinates. Marginal metadata is separated where evidenced.` } };
}
