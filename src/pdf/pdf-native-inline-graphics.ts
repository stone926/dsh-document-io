import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { unionVectorBoxes } from './pdfium-engine-vector.js';
import { isPdfWhitespace } from './pdf-native-source.js';

// Small filled paths can represent outlined letters, formulas or ornaments.
// Retain only geometric evidence in a clear gap between two text glyphs.
export class PdfInlineGraphics {
  private readonly bands = new Map<number, PdfiumBox[]>();
  private remaining = 100_000;

  constructor(boxes: readonly PdfiumBox[], private readonly top: number) {
    for (const box of boxes) {
      const band = Math.floor((box[1] + box[3]) / 32);
      const entries = this.bands.get(band);
      if (entries) entries.push(box);
      else this.bands.set(band, [box]);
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

  *markers(spans: readonly { end: number; char: PdfiumCharacter }[]) {
    let previous: (typeof spans)[number] | undefined;
    for (const span of spans) {
      if (this.remaining <= 0) return;
      if (isPdfWhitespace(span.char.text)) continue;
      if (span.char.generated || !span.char.bbox) { previous = undefined; continue; }
      if (previous) {
        const bbox = this.between(previous.char, span.char);
        if (bbox) yield { start: previous.end, end: previous.end, kind: 'graphic' as const, bbox };
      }
      previous = span;
    }
  }
}
