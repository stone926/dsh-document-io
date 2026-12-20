import type { PdfiumBox } from './pdfium-engine.js';
import type { PdfFigureLabel } from './pdf-native-figure-labels.js';

export interface FractionLayout {
  start: number;
  denominator: number;
  end: number;
  bar: PdfiumBox;
  subscript?: true;
}

// Fractions are stored inner first. A nested fraction must be contained
// entirely in one operand, and all participating ink must flank its rule.
export function validFractions(items: FractionLayout[], count: number) {
  if (!Array.isArray(items) || !items.length || items.length > 16) return false;
  for (const [index, item] of items.entries()) {
    if (!item || typeof item !== 'object') return false;
    const { start, denominator, end, bar, subscript } = item;
    if (![start, denominator, end].every(Number.isSafeInteger) || start < 0 || start >= denominator || denominator >= end || end > count
      || !Array.isArray(bar) || bar.length !== 4 || !bar.every(Number.isFinite) || bar[0] < 0 || bar[1] < 0
      || bar[3] <= bar[1] || bar[3] - bar[1] > 2.5 || bar[2] - bar[0] < 5 * (bar[3] - bar[1])
      || subscript !== undefined && (subscript !== true || !start)) return false;
    for (let i = 0; i < index; i++) {
      const a = items[i]!;
      if (a.end <= start || a.start >= end) continue;
      if (a.start < start || a.end > end || a.start < denominator && a.end > denominator) return false;
    }
  }
  return true;
}

export function fractionBounds(items: FractionLayout[], labels: PdfFigureLabel[]) {
  for (const { start, denominator, end, bar: [l, t, r, b] } of items) {
    for (const [a, z] of [[start, denominator], [denominator, end]] as const) {
      let left = Infinity, right = -Infinity;
      for (let i = a; i < z; i++) {
        const [x, y, u, v] = labels[i]!.bbox;
        if (a === start ? v > t : y < b) return false;
        left = Math.min(left, x);
        right = Math.max(right, u);
      }
      if (left < l - (r - l) * .08 || right > r + (r - l) * .08 || Math.abs(left + right - l - r) > .3 * (r - l)) return false;
    }
  }
  return true;
}

export function wrapFractions(items: FractionLayout[], tokens: { before: string; after: string }[], parts: string[]) {
  // Open outer tokens first and close them last. Simple small subscripts
  // can be read as one ratio without two further levels of braces.
  for (let i = items.length - 1; i >= 0; i--) {
    const { start, denominator, end, subscript } = items[i]!;
    const ratio = subscript && end - start === 2 && parts.slice(start, end).every(s => /^\p{N}+$/u.test(s));
    tokens[start]!.before += ratio ? '_{' : subscript ? '_{\\frac{' : '\\frac{';
    tokens[denominator]!.before += ratio ? '/' : '}{';
    tokens[end - 1]!.after = (ratio ? '}' : subscript ? '}}' : '}') + tokens[end - 1]!.after;
  }
}
