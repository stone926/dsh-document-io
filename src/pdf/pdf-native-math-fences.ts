import type { PdfiumCharacter } from './pdfium-engine.js';
import type { FencePair } from './pdfium-engine-compound.js';
import { maxSpatialChecks } from './pdf-native-policy.js';
import { positionedScriptGlyph } from './pdf-native-script-geometry.js';
import type { PdfInlineGraphicSpan } from './pdf-native-inline-graphics.js';

interface Fence { pair: FencePair; glyphs: ReadonlySet<PdfiumCharacter>; em: number }
export type MathFences = Map<PdfiumCharacter, Fence[]>;

const argument = /^[\p{L}\p{N}\p{Sm}\-*/=⋅×.,\\{}_^ ]{1,256}$/u;
const mathBody = (g: PdfiumCharacter) => /math/iu.test(g.fontName ?? '') || /\p{Math}/u.test(g.text);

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
    && /[\p{L}\p{N}\p{Sm}⋅] ?$/u.test(text.slice(Math.max(0, start - 3), start));
}

// Resolve against the whole page, then recheck the very same glyphs in
// reading order. A partial argument in a second row cannot acquire a pair.
export function mathFences(pairs?: FencePair[], characters?: readonly PdfiumCharacter[]): MathFences | undefined {
  if (!pairs?.length || !characters || characters.length * pairs.length > maxSpatialChecks) return;
  const glyphs = characters.filter(positionedScriptGlyph);
  const fences: MathFences = new Map();
  for (const [left, right] of pairs) {
    const height = left[3] - left[1], y = (left[1] + left[3]) / 2;
    const inside = glyphs.filter(({ bbox: [x, top, u, bottom] }) => u > left[0] + .03 * height && x < right[2] - .03 * height
      && bottom > left[1] && top < left[3]);
    if (!inside.length || inside.length > 128 || !inside.some(mathBody)) continue;
    const first = inside[0]!, em = Math.max(...inside.map(g => g.fontSize));
    const nested = pairs.filter(([a, b]) => a[0] > left[2] && b[2] < right[0] && a[1] >= left[1] && b[3] <= right[3]);
    const min = Math.min(...inside.map(g => g.bbox[0])), max = Math.max(...inside.map(g => g.bbox[2]));
    const preceding = nested.filter(([a]) => a[2] <= min && a[2] >= min - .3 * em);
    const trailing = nested.filter(([, b]) => b[0] >= max && b[0] <= max + .3 * em);
    if (em < height * .26 || em > height * 1.35
      || Math.min(min, ...preceding.map(([a]) => a[0])) - left[2] > em * .3
      || right[0] - Math.max(max, ...trailing.map(([, b]) => b[2])) > em * .3
      || !inside.every(g => !g.unicodeMapError && !g.glyphFinding && !g.unverifiedFontId
        && g.bbox[0] >= left[2] - em * .05 && g.bbox[2] <= right[0] + em * .05
        && g.bbox[1] >= left[1] - em * .10 && g.bbox[3] <= left[3] + em * .10)) continue;
    // A single line may be typeset with small scripts. Stacked terms need
    // taller bows. Coincident glyphs of competing text layers are ambiguous.
    if (height < 1.3 * em && inside.some(g => Math.abs(g.horizontalBaseline - first.horizontalBaseline) > em * .14)) continue;
    if (inside.some((g, i) => inside.slice(0, i).some(h => Math.abs(g.horizontalBaseline - h.horizontalBaseline) < .12 * em
      && Math.abs(g.bbox[0] - h.bbox[0]) < .06 * em))) continue;
    if (!inside.some(g => g.bbox[1] <= y + em * .2) || !inside.some(g => g.bbox[3] >= y - em * .2)) continue;
    const prior = fences.get(first) ?? [];
    if (prior.length >= 4 || prior.some(f => Math.abs(f.pair[0][0] - left[0]) < .01)) return;
    prior.push({ pair: [left, right], glyphs: new Set(inside), em });
    fences.set(first, prior);
  }
  return fences;
}

function style(text: string, spans: PdfInlineGraphicSpan[], fence: Fence, i: number) {
  // The first painted glyph may be a numerator. Include its generated
  // fraction tokens when the complete fraction lies between the bows.
  const { glyphs, em, pair } = fence;
  let a = i, b = i, n = 0;
  while (a && spans[a - 1]!.char.generated && spans[a - 1]!.char.text !== ' ') a--;
  for (; b < spans.length; b++) {
    const ch = spans[b]!.char;
    if (ch.generated || ch.text === ' ') continue;
    if (!glyphs.has(ch)) break;
    if (++n === glyphs.size) { b++; break; }
  }
  if (n !== glyphs.size) return;
  while (b < spans.length && spans[b]!.char.generated && spans[b]!.char.text === '}') b++;
  const space = spans[a - 1]?.char;
  const previous = spans[a - (space?.text === ' ' ? 2 : 1)]?.char;
  if (!positionedScriptGlyph(previous) || !mathBody(previous)) return;
  const dx = pair[0][0] - previous.bbox[2];
  if (dx < -.04 * em || dx > .56 * em) return;
  const start = spans[a]!.start, end = spans[b - 1]!.end;
  const compact = space?.text === ' ' && space.generated && /\p{L}$/u.test(previous.text) && dx <= .28 * em;
  if (validParentheses(pair, text, start, end)) {
    return { start, end, kind: 'parentheses' as const, pair, ...(compact && { compact: true as const }) };
  }
}

export function* parenthesisStyles(text: string, spans: PdfInlineGraphicSpan[], fences?: MathFences) {
  if (!fences?.size) return;
  for (const [i, span] of spans.entries()) {
    for (const fence of fences.get(span.char) ?? []) {
      const item = style(text, spans, fence, i);
      if (item) yield item;
    }
  }
}
