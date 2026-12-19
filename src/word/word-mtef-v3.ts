import { symbolFontTable, type SymbolFontTable } from '../font/symbol-maps.js';
import type { Node } from './word-mtef-reader.js';

// In v3, a text face stores a Unicode character, a symbol face can store
// a byte or glyph position. Only admit wide symbol values corroborated by
// the declared font's character map. Byte positions use the symbol decoder.
// The v3 font record is byte-preserving. Some writers use the local
// CP936 face name for SimSun (宋体) instead of its ASCII name.
const simSun936 = Buffer.from('cbcecce5', 'hex').toString('latin1');
const textFaces = new Set(['times new roman', 'bookman old style', 'mingliu', 'simsun', simSun936.toLowerCase()]);
const repertoire = new WeakMap<SymbolFontTable, Set<string>>();

function hasSymbol(font: string | null, code: number) {
  if (code < 0x100 || code >= 0xd800 && code <= 0xf8ff) return false;
  const table = symbolFontTable(font);
  if (!table) return false;
  let chars = repertoire.get(table);
  if (!chars) repertoire.set(table, chars = new Set(table.bytes.values()));
  return chars.has(String.fromCharCode(code));
}

export function legacyLiteral(face: number, font: string | null, code: number) {
  if (face < 0) {
    return (font !== null && textFaces.has(font.toLowerCase()) && code >= 0x20 && code <= 0x7e)
      || hasSymbol(font, code);
  }
  if (face === 11) return code === 0x2229 || code === 0x222a || hasSymbol('MT Extra', code);
  return code >= 256 || !(face === 4 || face === 5 || face === 6 && /\p{L}/u.test(String.fromCharCode(code)));
}

// Each operator has adjacent selectors for the two limit placements.
const LEGACY_BIG_OPS: readonly { canonical: number; glyphs: readonly number[] }[] = [
  { canonical: 16, glyphs: [0x2211] },
  { canonical: 17, glyphs: [0x220f] },
  { canonical: 18, glyphs: [0x2210] },
  { canonical: 19, glyphs: [0x222a, 0x22c3] },
  { canonical: 20, glyphs: [0x2229, 0x22c2] },
];

const isSlot = (node: Node | undefined): node is Extract<Node, { tag: 'line' | 'pile' }> =>
  node?.tag === 'line' || node?.tag === 'pile';

type Canonical = [selector: number, variation: number];

function legacyOperator(selector: number, variation: number, children: Node[]): Canonical | undefined {
  const [body, lower, upper] = children;
  if (!isSlot(body) || !isSlot(lower) || !isSlot(upper)) return;
  const op = LEGACY_BIG_OPS[Math.floor((selector - 29) / 2)];
  let count = 1, limits: number, glyphs: readonly number[], canonical: Canonical;
  if (op && variation < 3) {
    limits = [0x10, 0x30, 0][variation]!;
    glyphs = op.glyphs;
    canonical = [op.canonical, selector % 2 === 1 ? limits | 0x40 : limits];
  } else if (selector >= 21 && selector <= 26) {
    // Plain single, double and triple integrals save one sign per integral.
    const stacked = selector >= 24;
    count = 1 + (selector - 21) % 3;
    if (variation === 1) limits = 0x10;
    else if (variation === 0 && !stacked) limits = 0;
    else if (count === 1 && variation === (stacked ? 0 : 2)) limits = 0x30;
    else return;
    glyphs = [0x222b];
    canonical = [15, count | limits | (stacked ? 0x40 : 0)];
  } else return;
  if (!(limits & 0x10) && lower.children.length || !(limits & 0x20) && upper.children.length) return;
  if (children.length !== 3 + count || !children.slice(3).every(glyph => glyph.tag === 'char'
    && !glyph.embellishments.length && glyph.code !== null && glyphs.includes(glyph.code))) return;
  return canonical;
}

function hasTemplateGlyphs(children: Node[], start: number, ...codes: number[]) {
  return children.length === start + codes.length && children.slice(0, start).every(isSlot)
    && codes.every((code, i) => {
      const node = children[start + i];
      return node?.tag === 'char' && node.face === 22 && node.code === code && !node.embellishments.length;
    });
}

// The two extra glyphs are the drawn bracket pieces, not mathematical slots.
export function legacyBracketPieces(selector: number, children: Node[]) {
  return selector === 6 && hasTemplateGlyphs(children, 1, 0xf8f0, 0xf8fb)
    || selector === 7 && hasTemplateGlyphs(children, 1, 0xf8ee, 0xf8f9);
}

function customOperator(selector: number, variation: number, children: Node[]): Canonical | undefined {
  const [body, lower, upper, sign] = children;
  if (children.length !== 4 || !isSlot(body) || !sign || variation > 2 || selector === 42 && variation === 2) return;
  if (!(isSlot(lower) || lower?.tag === 'char') || !(isSlot(upper) || upper?.tag === 'char')) return;
  if (variation === 0 && (!isSlot(lower) || lower.children.length)
    || variation === 1 && (!isSlot(upper) || upper.children.length)) return;
  const glyphs = sign.tag === 'line' ? sign.children : [sign];
  if (!glyphs.length || !glyphs.every(n => n.tag === 'char' && !n.embellishments.length)) return;
  const limits = [0x20, 0x10, 0x30][variation]!;
  if (selector === 42 && glyphs.length === 1) return [21, limits];
  if (selector !== 43) return;
  // Named functions occupy a single operator slot. Validate all letters together.
  if (glyphs.length > 1 && !glyphs.every(n => n.tag === 'char' && n.face === 2 && n.code !== null
    && /[a-zA-Z]/.test(String.fromCharCode(n.code)))) return;
  const glyph = glyphs[0];
  const op = LEGACY_BIG_OPS.find(entry => glyph?.tag === 'char' && glyph.code !== null && entry.glyphs.includes(glyph.code));
  return [op?.canonical ?? 22, limits | 0x40];
}

export function legacyTemplate(selector: number, variation: number, children: Node[]): Canonical | undefined {
  if (selector <= 5 && variation < 3) return [selector, [3, 1, 2][variation]!];
  if ((selector === 6 || selector === 7) && !variation) return [selector, 3];
  if (!variation && selector >= 8 && selector <= 12) {
    const pair = ['[[', ']]', '][', '[)', '(]'][selector - 8]!;
    if (hasTemplateGlyphs(children, 1, pair.charCodeAt(0), pair.charCodeAt(1))) {
      return [9, '()[]'.indexOf(pair[0]!) | '()[]'.indexOf(pair[1]!) << 4];
    }
  }
  if (selector === 13 && variation < 2) return [10, variation];
  if (selector === 14 && variation < 2) return [11, 0];
  if ((selector === 15 || selector === 44) && variation < 3) return [[28, 27, 29][variation]!, Number(selector === 44)];
  if ((selector === 16 || selector === 17) && variation < 2) return [selector - 4, variation];
  if (selector >= 18 && selector <= 20 && variation < 2) return [14, ((selector - 17) << 4) | (variation ? 8 : 4)];
  if ((selector === 27 || selector === 28) && !variation
    && hasTemplateGlyphs(children, 2, selector === 27 ? 0xfe37 : 0xfe38)) return [24, Number(selector === 27)];
  if (selector === 41 && variation < 3 && children.length === 2 && children.every(isSlot)) {
    return [11, [2, 6, 3][variation]!];
  }
  if (selector === 42 || selector === 43) return customOperator(selector, variation, children);
  if (selector === 39 && variation < 3) return [23, [0x20, 0x10, 0x30][variation]!];
  if ((selector === 46 || selector === 47) && variation < 3) return [31, variation + 1 | (selector === 46 ? 4 : 0)];
  return legacyOperator(selector, variation, children);
}
