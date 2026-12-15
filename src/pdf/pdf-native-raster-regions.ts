import type { PdfLayout } from './pdf-native-layout.js';
import { PDF_MIN_LINE_WIDTH } from './pdf-native-policy.js';
import { isPdfWhitespace } from './pdf-native-source.js';
import type { PdfiumBox, PdfiumPage } from './pdfium-engine.js';
import type { PdfiumMaskedPaint } from './pdfium-engine-objects.js';
import { IMAGE_RESOURCE_LEAF } from '../resource-uri.js';

export type PdfRasterRegion = PdfiumMaskedPaint & (
  { placement: 'above-text' } | { placement: 'next-to-text'; sourceLine: number }
);

export function pdfRasterRegionNote(page: number, above: number, adjacent: number) {
  const parts = [];
  if (above) parts.push(`${above} above`);
  if (adjacent) parts.push(`${adjacent} beside`);
  const route = `pages/${page}/${IMAGE_RESOURCE_LEAF}`;
  const note = `[Masked graphics ${parts.join(', ')} text. See ${route}]`;
  return note.length <= PDF_MIN_LINE_WIDTH ? note : `[Masked graphics near text. See ${route}]`;
}

function lineInk(characters: PdfiumPage['characters'], layout: PdfLayout) {
  const ink = new Map<number, PdfiumBox[]>();
  let line = 1, previousCr = false;
  for (const glyph of characters) {
    if (!glyph.generated && glyph.bbox && !isPdfWhitespace(glyph.text) && layout.lines.get(line)?.contentLayer === 'body') {
      const boxes = ink.get(line);
      if (boxes) boxes.push(glyph.bbox);
      else ink.set(line, [glyph.bbox]);
    }
    for (const scalar of glyph.text) {
      if (scalar === '\r' || scalar === '\n' && !previousCr) line++;
      previousCr = scalar === '\r';
    }
  }
  return ink;
}

export function pdfRasterRegions(page: PdfiumPage, characters: PdfiumPage['characters'] | undefined, layout: PdfLayout | undefined): PdfRasterRegion[] {
  const paints = page.maskedPaints;
  if (!paints?.length || !characters || !layout) return [];
  const ink = lineInk(characters, layout);
  const first = layout.order.find(line => ink.has(line));
  const firstBox = first === undefined ? undefined : layout.lines.get(first)?.bbox;
  if (!firstBox) return [];
  const regions: PdfRasterRegion[] = [];
  for (const paint of paints) {
    const [left, top, right, bottom] = paint.bbox, width = right - left, height = bottom - top;
    if (bottom < firstBox[1] && bottom <= page.height / 5 && height >= 0.012 * page.height
      && height < page.height / 8 && width < page.width * 0.65 && right > firstBox[0] && left < firstBox[2]) {
      regions.push({ ...paint, placement: 'above-text' });
      continue;
    }
    let sourceLine: number | undefined;
    for (const [line, boxes] of ink) {
      const bounds = layout.lines.get(line)?.bbox;
      if (!bounds) continue;
      const lineHeight = bounds[3] - bounds[1];
      const overlap = Math.min(bottom, bounds[3]) - Math.max(top, bounds[1]);
      if (overlap < height / 2 || height < lineHeight / 4 || height > lineHeight * 1.25 || width > lineHeight * 1.5) continue;
      const clearance = lineHeight / 2;
      let next = Infinity, previous = -Infinity, covered = false;
      for (const box of boxes) {
        if (box[2] <= left) previous = Math.max(previous, box[2]);
        else if (box[0] >= right) next = Math.min(next, box[0]);
        else if (box[1] < bottom && top < box[3]) { covered = true; break; }
      }
      if (covered || next - right > clearance || (Number.isFinite(previous) && left - previous > clearance)) continue;
      if (sourceLine !== undefined) { sourceLine = undefined; break; }
      sourceLine = line;
    }
    if (sourceLine !== undefined) regions.push({ ...paint, placement: 'next-to-text', sourceLine });
  }
  return regions.sort((left, right) => left.bbox[1] - right.bbox[1] || left.bbox[0] - right.bbox[0]);
}
