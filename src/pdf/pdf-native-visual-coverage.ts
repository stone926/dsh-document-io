import { unionVectorBoxes } from './pdfium-engine-vector.js';
import { isPdfWhitespace } from './pdf-native-source.js';
import type { PdfLayout } from './pdf-native-layout.js';
import type { PdfDiagnosticAlert } from './pdf-native-diagnostics.js';
import type { PdfRasterRegion } from './pdf-native-raster-regions.js';
import type { PdfiumBox, PdfiumCharacter, PdfiumImageObject, PdfiumPage } from './pdfium-engine.js';
import { relativePosition } from '../office/office-reading-order.js';

export interface PdfVisualCoverage {
  sparseOverImagePercent?: number;
  embeddedVisualCount?: number;
  imagePosition?: string;
  scannedTextLayer?: true;
  vectorDiagramCount?: number;
}

import { PDF_VISUAL_ONLY_MARKER } from '../line-marker.js';
export { PDF_VISUAL_ONLY_MARKER };

export const PDF_VISUAL_GRAPHICS_CODE = 'PDF_VISUAL_GRAPHICS_PRESENT';
export const PDF_VECTOR_NOTE_REASON = 'vector-diagram-note';
const PDF_VECTOR_BUDGET_CODE = 'PDF_VECTOR_GEOMETRY_INCOMPLETE';
export const MAX_PDF_VECTOR_REGIONS = 64;

export function pdfVectorDiagramNote(_page: number, count: number): string {
  return '[' + count + ' vector region' + (count === 1 ? '' : 's') + ']';
}

// Suppress a generic region count only for the drawings already located
// by two or more positioned labels. The full alert and geometry remain.
export function uncoveredVectorRegions(boxes: readonly PdfiumBox[], mappings: Iterable<unknown>) {
  const labels: PdfiumBox[] = [];
  for (const mapping of mappings) {
    const row = mapping as { diagram?: unknown; figureLabels?: { bbox: PdfiumBox }[] } | null;
    if (!row?.diagram || !Array.isArray(row.figureLabels)) continue;
    for (const item of row.figureLabels) {
      if (Array.isArray(item?.bbox) && item.bbox.length === 4 && item.bbox.every(Number.isFinite)) labels.push(item.bbox);
      if (labels.length > 512) return boxes.length;
    }
  }
  return boxes.filter(box => labels.filter(label => contains(box, label)).length < 2).length;
}

export function pdfVectorDiagramAlert(count: number): PdfDiagnosticAlert {
  return {
    code: PDF_VISUAL_GRAPHICS_CODE,
    severity: 'info',
    count,
    params: { vectorRegions: count },
    message: `Vector drawings (${count} region(s)) appear outside the extracted text layer. Inspect the page image`,
  };
}

export function pdfVectorBudgetAlert(): PdfDiagnosticAlert {
  return { code: PDF_VECTOR_BUDGET_CODE, severity: 'info', message: 'Vector geometry analysis reached its spatial budget. Inspect the page image for additional drawings' };
}

const OCR_FONT_PATTERN = /^(?:\*.+-\d{3,}|.*(?:GlyphLessFont|HiddenHorzOCR).*)$/iu;

export function pdfSparseTextNote(_page: number, percent: number): string {
  return '[Image ' + percent + '% · sparse text]';
}

export function pdfVisualGraphicsNote(count: number, position?: string): string {
  return count > 1 ? '[' + count + ' large images]' : position ? '[image · ' + position + ']' : '[large image]';
}

function boxArea(box: PdfiumBox): number {
  return Math.max(0, box[2] - box[0]) * Math.max(0, box[3] - box[1]);
}

function contains(frame: PdfiumBox, box: PdfiumBox) {
  return frame[0] <= box[0] && frame[1] <= box[1] && frame[2] >= box[2] && frame[3] >= box[3];
}

export const PDF_FIGURE_END = '[end figure labels]';
export function pdfFigureStart(page: number) {
  return '[figure labels · pages/' + page + ']';
}

export interface PdfFigureRegion { bbox: PdfiumBox; start: number; end: number; composite?: true }

export function framedPdfFigures(page: PdfiumPage, layout: PdfLayout | undefined) {
  if (!layout || layout.panels || !page.imageObjects?.length || !page.strokedFrames?.length && !layout.figureFrames?.size) return;
  const regions: PdfFigureRegion[] = [];
  const area = page.width * page.height;
  for (const frame of page.strokedFrames ?? []) {
    if (boxArea(frame) > area * 0.8 || !page.imageObjects.some(image =>
      contains(frame, image.bbox) && boxArea(image.bbox) >= area * 0.018 && image.pixelWidth >= 120 && image.pixelHeight >= 80)) continue;
    const indices = layout.order.map((line, index) => {
      const location = layout.lines.get(line);
      return location?.bbox && location.contentLayer === 'body' && contains(frame, location.bbox) ? index : -1;
    }).filter(index => index >= 0);
    const start = indices[0], end = indices.at(-1);
    if (start === undefined || end === undefined || indices.length < 2 || end - start + 1 !== indices.length) continue;
    regions.push({ bbox: frame, start, end });
  }
  if (layout.figureFrames?.size && regions.length < 128) {
    const groups = new Map<PdfiumBox, { bbox: PdfiumBox; start: number; end: number; count: number }>();
    for (const [i, line] of layout.order.entries()) {
      const frame = layout.figureFrames.get(line);
      if (!frame) continue;
      const box = layout.lines.get(line)?.bbox;
      if (!box) continue;
      const group = groups.get(frame) ?? { bbox: frame, start: i, end: i, count: 0 };
      group.bbox = unionVectorBoxes(group.bbox, box);
      group.end = i;
      group.count++;
      groups.set(frame, group);
    }
    for (const [frame, { bbox, start, end, count }] of groups) {
      if (count < 4 || count !== end - start + 1 || boxArea(frame) < area * .02 || boxArea(bbox) > area * .65
        || bbox[0] < 0 || bbox[1] < 0 || bbox[2] > page.width || bbox[3] > page.height
        || regions.some(region => region.start <= end && region.end >= start)) continue;
      regions.push({ bbox, start, end, composite: true });
      if (regions.length === 128) break;
    }
  }
  regions.sort((a, b) => a.start - b.start);
  if (!regions.length || regions.some((region, i) => i > 0 && region.start <= regions[i - 1]!.end)) return undefined;
  return regions;
}

function boxIou(a: PdfiumBox, b: PdfiumBox): number {
  const x0 = Math.max(a[0], b[0]), y0 = Math.max(a[1], b[1]);
  const x1 = Math.min(a[2], b[2]), y1 = Math.min(a[3], b[3]);
  const inter = Math.max(0, x1 - x0) * Math.max(0, y1 - y0);
  if (inter <= 0) return 0;
  const union = boxArea(a) + boxArea(b) - inter;
  return union > 0 ? inter / union : 0;
}

function deduplicateImages(images: readonly PdfiumImageObject[]): PdfiumImageObject[] {
  const sorted = [...images].sort((a, b) => boxArea(b.bbox) - boxArea(a.bbox));
  const kept: PdfiumImageObject[] = [];
  for (const image of sorted) {
    if (kept.some(existing => boxIou(existing.bbox, image.bbox) >= 0.75)) continue;
    kept.push(image);
  }
  return kept;
}

function fullPageCoverageRatio(images: readonly PdfiumImageObject[], pageWidth: number, pageHeight: number): number {
  const pageArea = pageWidth * pageHeight;
  let maxSingle = 0;
  const strips: [number, number][] = [];
  for (const image of images) {
    const w = image.bbox[2] - image.bbox[0];
    const h = image.bbox[3] - image.bbox[1];
    maxSingle = Math.max(maxSingle, (w * h) / pageArea);
    if (w >= pageWidth * 0.75 && h >= pageHeight * 0.05) {
      strips.push([image.bbox[1], image.bbox[3]]);
    }
  }
  let stripRatio = 0;
  if (strips.length >= 2) {
    strips.sort((a, b) => a[0] - b[0]);
    let mergedHeight = 0;
    let [curStart, curEnd] = strips[0]!;
    for (let i = 1; i < strips.length; i++) {
      const [start, end] = strips[i]!;
      if (start <= curEnd + 2) curEnd = Math.max(curEnd, end);
      else {
        mergedHeight += Math.max(0, curEnd - curStart);
        curStart = start;
        curEnd = end;
      }
    }
    mergedHeight += Math.max(0, curEnd - curStart);
    stripRatio = Math.min(1, mergedHeight / pageHeight);
  }
  return Math.min(1, Math.max(maxSingle, stripRatio));
}

export function analyzePdfVisualCoverage(
  page: PdfiumPage,
  characters: readonly PdfiumCharacter[] | undefined,
  nonWhitespaceCharacters: number,
  rasterRegions: readonly PdfRasterRegion[],
): PdfVisualCoverage | undefined {
  if (!page.imageObjects?.length || !(page.width > 0) || !(page.height > 0)) return undefined;
  const pageArea = page.width * page.height;
  const images = deduplicateImages(page.imageObjects);
  const fullRatio = fullPageCoverageRatio(images, page.width, page.height);
  const result: PdfVisualCoverage = {};

  if (nonWhitespaceCharacters > 0 && nonWhitespaceCharacters < 120 && fullRatio >= 0.70) {
    result.sparseOverImagePercent = Math.min(100, Math.round(fullRatio * 100));
  } else if (nonWhitespaceCharacters >= 20 && fullRatio >= 0.75 && characters?.length) {
    let total = 0, invisible = 0, ocrFont = 0;
    for (const ch of characters) {
      if (ch.generated || isPdfWhitespace(ch.text)) continue;
      total++;
      if (ch.textRenderMode === 3) invisible++;
      if (ch.fontName && OCR_FONT_PATTERN.test(ch.fontName)) ocrFont++;
    }
    if (total > 0 && (invisible / total >= 0.50 || ocrFont / total >= 0.50)) {
      result.scannedTextLayer = true;
    }
  }

  if (!result.sparseOverImagePercent && !result.scannedTextLayer && nonWhitespaceCharacters > 0 && rasterRegions.length === 0) {
    const centers: [number, number][] = [];
    if (characters) {
      for (const ch of characters) {
        if (ch.generated || !ch.bbox || isPdfWhitespace(ch.text)) continue;
        centers.push([(ch.bbox[0] + ch.bbox[2]) / 2, (ch.bbox[1] + ch.bbox[3]) / 2]);
      }
    }
    let embeddedVisualCount = 0, position: string | undefined;
    for (const image of images) {
      const [x0, y0, x1, y1] = image.bbox;
      const w = x1 - x0, h = y1 - y0;
      const ratio = (w * h) / pageArea;
      if (ratio < 0.10 || ratio >= 0.70) continue;
      if (image.pixelWidth < 120 || image.pixelHeight < 80) continue;
      if (w < page.width * 0.12 || h < page.height * 0.08) continue;
      let inside = 0;
      for (const [cx, cy] of centers) {
        if (cx > x0 + 2 && cx < x1 - 2 && cy > y0 + 2 && cy < y1 - 2) inside++;
      }
      if (centers.length > 0 && inside / centers.length >= 0.45) continue;
      if (++embeddedVisualCount === 1) position = relativePosition(image.bbox, page);
    }
    if (embeddedVisualCount > 0) result.embeddedVisualCount = embeddedVisualCount;
    if (embeddedVisualCount === 1 && position) result.imagePosition = position;
  }

  return Object.keys(result).length ? result : undefined;
}
