import type { PdfiumCharacter } from './pdfium-engine.js';
import type { FencePair } from './pdfium-engine-compound.js';
import { maxSpatialChecks } from './pdf-native-policy.js';
import { positionedScriptGlyph, sameScriptBaseline } from './pdf-native-script-geometry.js';
import type { PdfInlineGraphicSpan } from './pdf-native-inline-graphics.js';

interface Fence { pair: FencePair; glyphs: PdfiumCharacter[] }
export type MathFences = Map<PdfiumCharacter, Fence>;

const argument = /^[\p{L}\p{N}+\-−*/=÷×., ]{1,64}$/u;

export function validParentheses(pair: unknown, text: string, start: number, end: number) {
  if (!Array.isArray(pair) || pair.length !== 2 || !pair.every(b => Array.isArray(b) && b.length === 4
    && b.every(Number.isFinite) && b[0] >= 0 && b[1] >= 0 && b[0] < b[2] && b[1] < b[3])) return false;
  const [a, b] = pair as FencePair;
  const height = a[3] - a[1], gap = b[0] - a[2];
  const inside = text.slice(start, end);
  return height >= 4 && height <= 90 && gap >= .15 * height && gap <= 18 * height
    && Math.abs(a[1] - b[1]) <= .03 * height && Math.abs(a[3] - b[3]) <= .03 * height
    && Math.abs(a[2] - a[0] - b[2] + b[0]) <= .03 * height
    && argument.test(inside) && /[\p{L}\p{N}]/u.test(inside) && inside.trim() === inside
    && /\p{L} ?$/u.test(text.slice(Math.max(0, start - 3), start));
}

// Resolve against the whole page, then recheck the very same glyphs in
// reading order. A partial argument in a second row cannot acquire a pair.
export function mathFences(pairs?: FencePair[], characters?: readonly PdfiumCharacter[]): MathFences | undefined {
  if (!pairs?.length || !characters || characters.length * pairs.length > maxSpatialChecks) return;
  const glyphs = characters.filter(positionedScriptGlyph);
  const fences: MathFences = new Map();
  const used = new Set<PdfiumCharacter>();
  for (const [left, right] of pairs) {
    const height = left[3] - left[1];
    const inside = glyphs.filter(({ bbox: [x, y, u, v] }) => u > left[0] + .03 * height && x < right[2] - .03 * height
      && v > left[1] && y < left[3]);
    const first = inside[0], last = inside.at(-1);
    if (!first || !last || inside.length > 64 || first.fontSize < height * .6 || first.fontSize > height * 1.35
      || first.bbox[0] - left[2] > height * .3 || right[0] - last.bbox[2] > height * .3
      || !inside.every((g, i) => !g.unicodeMapError && !g.glyphFinding && !g.unverifiedFontId && sameScriptBaseline(first, g)
        && g.bbox[0] >= left[2] - height * .05 && g.bbox[2] <= right[0] + height * .05
        && g.bbox[1] >= left[1] - height * .1 && g.bbox[3] <= left[3] + height * .1
        && (!i || inside[i - 1]!.bbox[2] - g.bbox[0] < height * .08))) continue;
    if (inside.some(g => used.has(g))) return;
    for (const g of inside) used.add(g);
    fences.set(first, { pair: [left, right], glyphs: inside });
  }
  return fences;
}

export function* parenthesisStyles(text: string, spans: PdfInlineGraphicSpan[], fences?: MathFences) {
  if (!fences?.size) return;
  for (const [i, span] of spans.entries()) {
    const fence = fences.get(span.char);
    if (!fence) continue;
    const space = spans[i - 1]?.char;
    const previous = spans[i - (space?.text === ' ' ? 2 : 1)]?.char;
    if (!positionedScriptGlyph(previous) || !positionedScriptGlyph(span.char)
      || !sameScriptBaseline(previous, span.char) || !/\p{L}$/u.test(previous.text)
      || !(/math/iu.test(previous.fontName ?? '') || /\p{Math}/u.test(previous.text))) continue;
    const dx = fence.pair[0][0] - previous.bbox[2];
    if (dx < -.04 * previous.fontSize || dx > .28 * previous.fontSize) continue;
    let n = 0, j = i;
    for (; j < spans.length; j++) {
      const ch = spans[j]!.char;
      if (ch.text === ' ') continue;
      if (ch !== fence.glyphs[n] || ++n === fence.glyphs.length) break;
    }
    const end = spans[j]?.end;
    if (n === fence.glyphs.length && end && validParentheses(fence.pair, text, span.start, end)) {
      yield { start: span.start, end, kind: 'parentheses' as const, pair: fence.pair,
        ...(space?.text === ' ' && space.generated && { compact: true as const }) };
    }
  }
}
