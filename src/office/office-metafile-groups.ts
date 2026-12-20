import type { EquationGlyph as Glyph, MathRule as Stroke, EquationAtom as Insert } from './office-metafile-equation.js';

type Row = { text: string; baseline: number };
type ReadRow = (glyphs: Glyph[], insert?: Insert) => Row | undefined;
const byY = (a: Glyph, b: Glyph) => a.y - b.y;
export const isParenPiece = (g: Glyph) => /^[⎛⎜⎝⎞⎟⎠]$/u.test(g.text);

// Each scalable parenthesis consists of a top, one or more extenders and
// a bottom. The two sides must agree on every join, including the pitch.
function enclosure(left: Glyph[], right: Glyph[], em: number) {
  left.sort(byY);
  right.sort(byY);
  if (!/^⎛⎜+⎝$/u.test(left.map(g => g.text).join('')) ||
      !/^⎞⎟+⎠$/u.test(right.map(g => g.text).join('')) || left.length !== right.length) return;
  const a = left[0]!, b = right[0]!;
  if (a.x + em / 2 >= b.x || a.font !== 'Symbol') return;
  for (const [i, g] of left.entries()) {
    const h = right[i]!;
    if (g.x !== a.x || h.x !== b.x || g.y !== h.y || g.font !== a.font || h.font !== a.font ||
        g.height !== em || h.height !== em) return;
    const advance = i && (g.y - left[i - 1]!.y) / em;
    if (i && (advance < 0.5 || advance > 1.1)) return;
  }
  return { top: a.y, bottom: left.at(-1)!.y, left: a.x, right: b.x };
}

// A sequence of parenthesized, two-row stacks in the same fraction band.
// One baseline per row and the absence of a dividing line distinguish a stack from a fraction.
function stacks(glyphs: Glyph[], em: number, read: ReadRow): Row | undefined {
  const columns = new Map<number, Glyph[]>();
  for (const g of glyphs.filter(isParenPiece).sort((a, b) => a.x - b.x)) {
    const column = columns.get(g.x) ?? [];
    column.push(g);
    columns.set(g.x, column);
  }
  if (!columns.size || columns.size % 2) return;
  const sides = [...columns.values()];
  let remaining = glyphs.filter(g => !isParenPiece(g)), text = '', baseline = 0;
  for (let i = 0; i < sides.length; i += 2) {
    const box = enclosure(sides[i]!, sides[i + 1]!, em);
    if (!box || box.bottom - box.top < em || box.bottom - box.top > 2 * em) return;
    const content = remaining.filter(g => g.x > box.left && g.x < box.right);
    remaining = remaining.filter(g => g.x <= box.left || g.x >= box.right);
    const top = content.filter(g => Math.abs(g.y - box.top) <= em / 4);
    const bottom = content.filter(g => Math.abs(g.y - box.bottom) <= em / 4);
    if (top.length + bottom.length !== content.length || content.some(g => g.height !== em)) return;
    const a = read(top), b = read(bottom);
    if (!a || !b || b.baseline - a.baseline < em) return;
    const center = (a.baseline + b.baseline) / 2;
    if (i && center !== baseline) return;
    baseline = center;
    text += '\\binom{' + a.text + '}{' + b.text + '}';
  }
  if (!remaining.length) return { text, baseline };
}

function radical(glyphs: Glyph[], lines: Stroke[], em: number, read: ReadRow): Row | undefined {
  if (lines.length !== 4) return;
  const [lead, down, up, bar] = lines;
  if (lead?.endY === undefined || down?.endY === undefined || up?.endY === undefined || !bar || bar.endY !== undefined) return;
  // The check mark has a short rising lead, a heavier downstroke, a steep
  // upstroke and a horizontal roof. WMF joins can differ by half a pen.
  const joined = (a: Stroke, b: Stroke) => Math.abs(a.right - b.left) <= a.width &&
    Math.abs(a.endY! - b.y) <= a.width;
  if (!joined(lead, down) || !joined(down, up) || !joined(up, bar) ||
      lead.width !== up.width || up.width !== bar.width || down.width !== 2 * up.width ||
      lead.endY >= lead.y || down.endY <= down.y || up.endY >= up.y ||
      lead.right - lead.left > em / 3 || lead.y - lead.endY > em / 4 ||
      down.endY - down.y < em / 5 || down.endY - down.y > em / 2 ||
      up.y - up.endY < em * 0.7 || up.y - up.endY > em * 1.3 ||
      up.y - up.endY < 2 * (up.right - up.left) || up.right - lead.left > em ||
      bar.right - bar.left < em / 4 || glyphs.some(g => g.x < bar.left - em / 32 || g.x >= bar.right || g.y <= bar.y)) return;
  const content = read(glyphs);
  if (!content || content.baseline - bar.y < em / 2 || content.baseline - bar.y > em ||
      Math.abs(content.baseline - up.y) > em / 5) return;
  return { text: '\\sqrt{' + content.text + '}', baseline: content.baseline };
}

function group(glyphs: Glyph[], strokes: Stroke[], em: number, read: ReadRow): Row | undefined {
  if (!glyphs.length) return;
  if (glyphs.some(isParenPiece)) return strokes.length ? undefined : stacks(glyphs, em, read);
  if (!strokes.length) return read(glyphs);
  if (strokes.length === 1) return groupedFraction(glyphs, strokes, em, read);
  return radical(glyphs, strokes, em, read);
}

// Split on one outer rule. A nested fraction consumes one remaining rule,
// so recursion stops after one level. Every glyph and stroke must belong
// to the enclosing row, its numerator, or its denominator.
export function groupedFraction(glyphs: Glyph[], strokes: Stroke[], em: number, read: ReadRow): Row | undefined {
  if (strokes.some(s => s.width <= 0 || s.width > em / 16 || s.left >= s.right)) return;
  const bar = strokes.find(s => s.endY === undefined && s.right - s.left >= em / 4 &&
    strokes.every(t => t === s || t.left > s.left && t.right < s.right));
  if (!bar) return;
  const above: Stroke[] = [], below: Stroke[] = [];
  for (const s of strokes) {
    if (s === bar) continue;
    const end = s.endY ?? s.y;
    if (Math.max(s.y, end) < bar.y) above.push(s);
    else if (Math.min(s.y, end) > bar.y) below.push(s);
    else return;
  }
  const upper: Glyph[] = [], lower: Glyph[] = [], outer: Glyph[] = [];
  for (const g of glyphs) {
    if (g.x < bar.left - em / 32 || g.x >= bar.right) outer.push(g);
    else if (g.y < bar.y) upper.push(g);
    else if (g.y > bar.y) lower.push(g);
    else return;
  }
  const a = group(upper, above, em, read), b = group(lower, below, em, read);
  if (!a || !b || bar.y - a.baseline < em / 4 || bar.y - a.baseline > em * 1.5 ||
      b.baseline - bar.y < em * 0.8 || b.baseline - bar.y > em * 2) return;
  let x = bar.left, value = '\\frac{' + a.text + '}{' + b.text + '}';
  const parts = outer.filter(isParenPiece);
  if (parts.length) {
    const box = enclosure(parts.filter(g => g.x < bar.left), parts.filter(g => g.x >= bar.right), em);
    if (!box || bar.left - box.left > em || box.right - bar.right > em / 2 ||
        box.top >= a.baseline || box.bottom <= b.baseline ||
        Math.abs((box.top + box.bottom) / 2 - bar.y) > em / 2 ||
        outer.some(g => !isParenPiece(g) && g.x >= box.left && g.x <= box.right)) return;
    x = box.left;
    value = '\\left(' + value + '\\right)';
  }
  return read(outer.filter(g => !isParenPiece(g)), { value, x, y: bar.y + em / 4, height: em });
}
