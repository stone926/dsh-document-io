import type { PdfiumBox, PdfiumCharacter, PdfiumImageObject } from './pdfium-engine.js';
import { unionVectorBoxes } from './pdfium-engine-vector.js';
import type { PdfRasterRegion } from './pdf-native-raster-regions.js';
import { isPdfWhitespace } from './pdf-native-source.js';

const MAX_INLINE_GRAPHICS_PER_LINE = 6;
const MAX_GEOMETRY_CHECKS = 100_000;

export interface PdfInlineGraphicExtras {
  rasterRegions?: readonly PdfRasterRegion[];
  imageObjects?: readonly PdfiumImageObject[];
  horizontalStyleRules?: readonly PdfiumBox[];
}

export interface PdfInlineGraphicSpan {
  start: number;
  end: number;
  char: PdfiumCharacter;
}

export interface PdfInlineGraphicMarker {
  start: number;
  end: number;
  kind: 'graphic';
  bbox: PdfiumBox;
}

function boxesOverlap(a: PdfiumBox, b: PdfiumBox, pad = 0): boolean {
  return a[0] < b[2] + pad && a[2] > b[0] - pad && a[1] < b[3] + pad && a[3] > b[1] - pad;
}

type Positioned = PdfInlineGraphicSpan & { char: PdfiumCharacter & { bbox: PdfiumBox } };

function addBox(index: Map<number, PdfiumBox[]>, key: number, box: PdfiumBox) {
  const boxes = index.get(key);
  if (boxes) boxes.push(box);
  else index.set(key, [box]);
}

function bandOf(box: PdfiumBox) {
  return Math.floor((box[1] + box[3]) / 32);
}

// Count distinct rows, so repeated paints of a single symbol are not bullets.
function repeatedRows(boxes: readonly PdfiumBox[]) {
  const rows = new Map<string, Set<number>>();
  const key = (b: PdfiumBox) => [b[0], b[2] - b[0], b[3] - b[1]].map(Math.round).join(':');
  for (const box of boxes) {
    const id = key(box);
    const group = rows.get(id) ?? new Set<number>();
    group.add(Math.round(box[1]));
    rows.set(id, group);
  }
  return (box: PdfiumBox) => rows.get(key(box))!.size >= 3;
}

// Small filled paths and inline raster images can represent outlined letters, formulas or symbols.
// Retain only geometric evidence placed cleanly inline with text glyphs.
export class PdfInlineGraphics {
  private readonly bands = new Map<number, PdfiumBox[]>();
  private readonly candidates = new Map<number, PdfiumBox[]>();
  private readonly lineRasters = new Map<number, PdfiumBox[]>();
  // Additional image searches cannot spend the contour pass's budget.
  private remaining = MAX_GEOMETRY_CHECKS;
  private extraRemaining = MAX_GEOMETRY_CHECKS;

  constructor(boxes: readonly PdfiumBox[], private readonly top: number, extras?: PdfInlineGraphicExtras) {
    for (const box of boxes) addBox(this.bands, bandOf(box), box);
    if (!extras) { this.extraRemaining = 0; return; }
    const images: PdfiumBox[] = [];
    for (const image of extras.imageObjects ?? []) {
      // Tiny mask carrier images have much larger bounds than the painted ink.
      // Their measured soft-mask regions are indexed separately below.
      if (image.pixelWidth >= 4 && image.pixelHeight >= 4 && image.bbox) images.push(image.bbox);
    }
    const rasters = extras.rasterRegions ?? [];
    const rules = extras.horizontalStyleRules ?? [];
    const repeated = repeatedRows([...images, ...boxes, ...rasters.map(r => r.bbox)]);
    let checks = MAX_GEOMETRY_CHECKS;
    const eligible = (box: PdfiumBox) => {
      const w = box[2] - box[0], h = box[3] - box[1];
      return box[0] >= 0 && box[1] >= 0 && w > 0 && h > 0 && w <= 8 * h && h <= 8 * w
        && !repeated(box) && !rules.some(rule => --checks < 0 || boxesOverlap(box, rule, .5));
    };
    for (const region of rasters) {
      if (checks < 0) return;
      if (region.placement === 'next-to-text' && eligible(region.bbox)) {
        addBox(this.lineRasters, region.sourceLine, region.bbox);
      }
    }
    for (const box of [...images, ...boxes]) {
      if (checks < 0) return;
      if (!eligible(box) || rasters.some(other => --checks < 0 || boxesOverlap(box, other.bbox, 1))) continue;
      addBox(this.candidates, bandOf(box), box);
    }
  }

  private between(left: PdfiumCharacter, right: PdfiumCharacter) {
    const a = left.bbox, b = right.bbox, em = Math.min(left.fontSize, right.fontSize);
    if (!a || !b || em < 3 || em > 48 || b[0] - a[2] < em * 1.2 || b[0] - a[2] > em * 30
      || left.horizontalBaseline === undefined || right.horizontalBaseline === undefined
      || Math.abs(left.horizontalBaseline - right.horizontalBaseline) > em * .12) return;
    const baseline = this.top - left.horizontalBaseline;
    if (!Number.isSafeInteger(Math.floor(baseline))) return;
    const candidates: PdfiumBox[] = [];
    for (let band = Math.floor((baseline - em) / 16); band <= Math.floor((baseline + em * .2) / 16); band++) {
      for (const box of this.bands.get(band) ?? []) {
        if (--this.remaining < 0) return;
        if (box[0] < a[2] || box[2] > b[0] || box[1] < baseline - em * 1.2 || box[3] > baseline + em * .25
          || box[3] - box[1] < em * .3 || box[2] - box[0] > em * 1.6) continue;
        candidates.push(box);
      }
    }
    if (candidates.length < 2) return;
    candidates.sort((a, b) => a[0] - b[0]);
    let bounds = candidates[0]!;
    for (let i = 1; i < candidates.length; i++) {
      const next = candidates[i]!;
      if (next[0] < bounds[2] - em * .12 || next[0] > bounds[2] + em * .7) return;
      bounds = unionVectorBoxes(bounds, next);
    }
    if (bounds[2] - bounds[0] >= em && bounds[0] - a[2] <= em * 1.5 && b[0] - bounds[2] <= em * 1.5) return bounds;
  }

  private *additionalMarkers(spans: Positioned[], sourceLines: readonly number[]): Generator<PdfInlineGraphicMarker> {
    if (!spans.length || this.extraRemaining <= 0 || !(this.lineRasters.size || this.candidates.size)) return;
    const first = spans[0]!, last = spans.at(-1)!;
    const em = first.char.fontSize, baseline = first.char.horizontalBaseline;
    if (!(em >= 3 && em <= 48) || baseline === undefined || !Number.isSafeInteger(Math.floor(this.top - baseline))) return;
    let top = Infinity, bottom = -Infinity;
    for (const { char } of spans) {
      if (char.horizontalBaseline === undefined || Math.abs(char.horizontalBaseline - baseline) > em * .25) return;
      top = Math.min(top, char.bbox[1]);
      bottom = Math.max(bottom, char.bbox[3]);
    }
    const boxes = sourceLines.flatMap(line => this.lineRasters.get(line) ?? []);
    for (let band = Math.floor((this.top - baseline - 1.4 * em) / 16);
      band <= Math.floor((this.top - baseline + .5 * em) / 16); band++) {
      for (const box of this.candidates.get(band) ?? []) {
        if (--this.extraRemaining < 0) return;
        boxes.push(box);
      }
    }
    for (const box of boxes) {
      const [l, t, r, b] = box, width = r - l, height = b - t;
      if (width < .25 * em || width > 12 * em || height < .35 * em || height > 2.2 * em
        || Math.min(b, bottom) - Math.max(t, top) < height / 2) continue;
      const leading = first.char.bbox[0] - r, trailing = l - last.char.bbox[2];
      // Avoid page logos, decorative images and non-monotonic text runs.
      if (Math.max(leading, trailing) > 1.5 * em || ((leading >= 0 || trailing >= 0) && height > 1.25 * em)) continue;
      let offset = leading >= 0 ? first.start : trailing >= 0 ? last.end : undefined;
      let previous: Positioned | undefined;
      for (const span of spans) {
        if (--this.extraRemaining < 0) return;
        if (boxesOverlap(box, span.char.bbox, -.5)) { offset = undefined; break; }
        if (previous && offset === undefined) {
          const before = l - previous.char.bbox[2], after = span.char.bbox[0] - r;
          if (before >= -.5 && after >= -.5 && Math.max(before, after) <= 1.5 * em && before + width + after >= .55 * em) {
            offset = previous.end;
          }
        }
        previous = span;
      }
      if (offset !== undefined) yield { start: offset, end: offset, kind: 'graphic', bbox: box };
    }
  }

  *markers(spans: readonly PdfInlineGraphicSpan[], sourceLines: readonly number[] = []): Generator<PdfInlineGraphicMarker> {
    const positioned: Positioned[] = [];
    const found = new Map<number, PdfInlineGraphicMarker>();
    let previous: PdfInlineGraphicSpan | undefined;
    let complete = true;
    for (const span of spans) {
      if (this.remaining <= 0 && this.extraRemaining <= 0) break;
      if (isPdfWhitespace(span.char.text)) continue;
      if (span.char.generated || !span.char.bbox) { previous = undefined; complete = false; continue; }
      positioned.push(span as Positioned);
      if (previous && this.bands.size && this.remaining > 0) {
        const bbox = this.between(previous.char, span.char);
        if (bbox) found.set(previous.end, { start: previous.end, end: previous.end, kind: 'graphic', bbox });
      }
      previous = span;
    }
    if (complete && found.size < MAX_INLINE_GRAPHICS_PER_LINE) {
      const extra = new Map<number, PdfInlineGraphicMarker>();
      for (const marker of this.additionalMarkers(positioned, sourceLines)) {
        if (!found.has(marker.start)) extra.set(marker.start, marker);
        if (extra.size + found.size > MAX_INLINE_GRAPHICS_PER_LINE) break;
      }
      if (extra.size + found.size <= MAX_INLINE_GRAPHICS_PER_LINE) {
        for (const [offset, marker] of extra) found.set(offset, marker);
      }
    }
    yield* [...found.values()].sort((a, b) => a.start - b.start);
  }
}
