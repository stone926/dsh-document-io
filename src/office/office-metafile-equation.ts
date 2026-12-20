import { groupedFraction, isParenPiece } from './office-metafile-groups.js';
import { latexText, normalizeLatex } from './office-math-latex.js';

export interface EquationGlyph { x: number; y: number; height: number; text: string; font: string; pos: number }
export interface MathRule { left: number; right: number; y: number; endY?: number; width: number; pos: number }
export interface EquationAtom { x: number; y: number; height: number; value: string }

const operators = new Map([['∑', '\\sum'], ['⋃', '\\bigcup'], ['∫', '\\int']]);
const hat = 'ˆ';
const letter = /^[a-zA-Zµ\p{Script=Greek}]$/u;
const formulaChars = /^[a-zA-Z0-9µ\p{Script=Greek}(),.+/=−≤≥<>≠∈⋯×]+$/u;
const byX = (a: { x: number }, b: { x: number }) => a.x - b.x;

// Require one common baseline and, for each attached script, a single
// smaller type size and a consistent vertical displacement.
function line(atoms: EquationAtom[], em: number, baseline: number): string | undefined {
  atoms.sort(byX);
  let result = '';
  for (let i = 0; i < atoms.length;) {
    const base = atoms[i++]!;
    if (base.height !== em || base.y !== baseline || i > 1 && atoms[i - 2]!.x === base.x) return;
    result += base.value;
    const first = atoms[i];
    if (!first || first.height === em) continue;
    const size = first.height / em, offset = (first.y - baseline) / em;
    if (size < 0.45 || size > 0.8 || first.x <= base.x || offset < -0.6 || offset > 0.4 || Math.abs(offset) < 0.15) return;
    if (!/[\p{L}\p{N})}]$/u.test(base.value)) return;
    if (/^\\[a-zA-Z]+\{\}$/.test(base.value)) result = result.slice(0, -2);
    let script = '';
    while (i < atoms.length && atoms[i]!.height !== em) {
      const next = atoms[i++]!;
      if (next.y !== first.y || next.height !== first.height || next.x === atoms[i - 2]!.x) return;
      script += next.value;
    }
    result += (offset > 0 ? '_{' : '^{') + script + '}';
  }
  return result || undefined;
}

function limit(atoms: EquationAtom[]) {
  const normal = atoms.reduce((a, b) => a.height >= b.height ? a : b);
  return line(atoms, normal.height, normal.y);
}

// A large operator has its own raised baseline and independent upper and
// lower lines. Only assign a limit to an unambiguous sign in the same band.
function band(glyphs: EquationGlyph[], em: number, labels: Map<EquationGlyph, string>, fractions: EquationAtom[] = []) {
  const signs = glyphs.filter(g => operators.has(g.text));
  const ordinary = glyphs.filter(g => !operators.has(g.text));
  const baseline = ordinary.find(g => g.height === em)?.y ?? fractions[0]?.y;
  if (baseline === undefined) return;
  const atoms: EquationAtom[] = [], limits = new Map(signs.map(sign => [sign, { upper: [] as EquationAtom[], lower: [] as EquationAtom[] }]));
  for (const g of ordinary) {
    const value = labels.get(g);
    if (!value) return;
    const atom = { x: g.x, y: g.y, height: g.height, value };
    const dy = (g.y - baseline) / em;
    if (Math.abs(dy) <= 0.6) { atoms.push(atom); continue; }
    if (g.height >= em * 0.8 || Math.abs(dy) > 1.3) return;
    const matches = signs.filter(s => g.x >= s.x - em / 2 && g.x < s.x + 1.3 * em);
    if (matches.length !== 1) return;
    const bound = limits.get(matches[0]!)!;
    (dy < 0 ? bound.upper : bound.lower).push(atom);
  }
  for (const [sign, { upper, lower }] of limits) {
    if (sign.height < 1.2 * em || sign.height > 1.5 * em || Math.abs(sign.y - baseline) > 0.35 * em
      || !lower.length || sign.text !== '∫' && !upper.length) return;
    const lo = limit(lower), hi = upper.length && limit(upper);
    if (!lo || upper.length && !hi) return;
    atoms.push({ x: sign.x, y: baseline, height: em, value: operators.get(sign.text) + '_{' + lo + '}' + (hi ? '^{' + hi + '}' : '') });
  }
  for (const fraction of fractions) {
    if (Math.abs(fraction.y - baseline) > em / 12) return;
    atoms.push({ ...fraction, y: baseline });
  }
  const text = line(atoms, em, baseline);
  if (text) return { text, baseline };
}

function labelGlyphs(glyphs: EquationGlyph[], labels: Map<EquationGlyph, string>, em: number) {
  const used = new Set<EquationGlyph>();
  for (const accent of glyphs) {
    if (accent.text !== hat) continue;
    if (accent.font !== 'Times New Roman' || accent.height !== em) return;
    const matches = glyphs.filter(g => letter.test(g.text) && g.height === em
      && accent.x > g.x && accent.x - g.x < 0.5 * em
      && accent.y >= g.y - 0.3 * em && accent.y <= g.y + 0.04 * em);
    const base = matches[0];
    if (!base || matches.length !== 1 || used.has(base)) return;
    used.add(base);
    labels.set(base, '\\hat{' + labels.get(base) + '}');
  }
  return glyphs.filter(g => g.text !== hat);
}

function bracedPair(glyphs: EquationGlyph[]) {
  const parts = glyphs.filter(g => /^[⎧⎨⎩]$/u.test(g.text)).sort((a, b) => a.y - b.y);
  const left = parts[0], middle = parts[1], last = parts[2];
  if (!left || !middle || !last || parts.map(g => g.text).join('') !== '⎧⎨⎩'
    || parts.some(g => g.height !== left.height || g.x !== left.x || g.font !== left.font)) return;
  const em = left.height;
  const step = middle.y - left.y;
  if (step < em / 2 || step > em || Math.abs(last.y - middle.y - step) > em / 16) return;
  const bands: EquationGlyph[][] = [[], []];
  for (const glyph of glyphs) {
    if (parts.includes(glyph)) continue;
    if (glyph.x <= left.x) return;
    bands[glyph.y < middle.y - em / 4 ? 0 : 1]!.push(glyph);
  }
  const rows = [];
  for (const [index, members] of bands.entries()) {
    const baseline = members.find(g => g.height === em)?.y;
    if (baseline === undefined || Math.abs(baseline - (index ? last.y : left.y)) > em / 4) return;
    const atoms: EquationAtom[] = [];
    let braces = 0;
    for (const glyph of members.sort(byX)) {
      const { x, y, height, text } = glyph;
      if (text === '{' || text === '}') {
        if (Math.abs(y - baseline) > em / 16 || height < em || height > 1.5 * em) return;
        if ((braces += text === '{' ? 1 : -1) < 0) return;
        atoms.push({ x, y: baseline, height: em, value: latexText(text) });
      } else {
        if (text !== ':' && !formulaChars.test(text)) return;
        atoms.push({ x, y, height, value: latexText(text.replaceAll('µ', 'μ')) });
      }
    }
    const row = line(atoms, em, baseline);
    if (!row || braces) return;
    rows.push(row);
  }
  return normalizeLatex('\\begin{cases}' + rows.join('\\\\') + '\\end{cases}').text;
}

// Every mark in a MathType preview must belong to a verified layout.
// Parenthesis pieces and sloping strokes require a complete group.
function equationLayout(glyphs: EquationGlyph[], rules: MathRule[]) {
  if (!glyphs.length || glyphs.length > 256 || rules.length > 16) return;
  if (!rules.length && glyphs.some(g => g.text === '⎧')) return bracedPair(glyphs);
  const grouped = glyphs.some(isParenPiece) || rules.some(s => s.endY !== undefined);
  const labels = new Map<EquationGlyph, string>();
  let em = 0, special = false;
  for (const g of glyphs) {
    if (operators.has(g.text) || g.text === hat) { special = true; continue; }
    if (!formulaChars.test(g.text) && !(grouped && (isParenPiece(g) || /^[{}]$/.test(g.text)))) return;
    em = Math.max(em, g.height);
    labels.set(g, latexText(g.text.replaceAll('µ', 'μ')));
  }
  if (!em || !special && !rules.length) return;
  if (grouped) {
    const result = groupedFraction(glyphs, rules, em, (pieces, insert) => {
      const row = labelGlyphs(pieces, labels, em);
      if (row) return band(row, em, labels, insert ? [insert] : []);
    });
    if (result) return normalizeLatex(result.text).text;
    return;
  }
  const fractions: EquationAtom[] = [], covered = new Set<EquationGlyph>();
  let right = -Infinity;
  for (const rule of rules.slice().sort((a, b) => a.left - b.left)) {
    if (rule.left <= right || rule.width > em / 16 || rule.right - rule.left < 0.25 * em) return;
    right = rule.right;
    // Italic glyph origins can precede the drawn ink by a small side bearing.
    const inside = glyphs.filter(g => g.x >= rule.left - em / 32 && g.x < rule.right);
    const above = inside.filter(g => g.y < rule.y), below = inside.filter(g => g.y > rule.y);
    if (above.length && below.length && inside.length === above.length + below.length) {
      const top = labelGlyphs(above, labels, em), bottom = labelGlyphs(below, labels, em);
      const a = top && band(top, em, labels), b = bottom && band(bottom, em, labels);
      if (!a || !b || rule.y - a.baseline < em / 4 || rule.y - a.baseline > em
        || b.baseline - rule.y < em * 0.8 || b.baseline - rule.y > 2 * em) return;
      for (const g of inside) covered.add(g);
      fractions.push({ x: rule.left, y: rule.y + em / 4, height: em, value: '\\frac{' + a.text + '}{' + b.text + '}' });
    } else {
      const candidates = glyphs.filter(g => letter.test(g.text) && g.height === em && !covered.has(g)
        && Math.abs(g.x - rule.left) <= 0.2 * em && g.y - rule.y >= 0.45 * em && g.y - rule.y <= 0.85 * em);
      const base = candidates[0];
      if (!base || candidates.length !== 1 || rule.right - rule.left > em
        || inside.some(g => g !== base && g.text !== hat)) return;
      labels.set(base, '\\overline{' + labels.get(base) + '}');
    }
  }
  const rest = labelGlyphs(glyphs.filter(g => !covered.has(g)), labels, em);
  const outer = rest && band(rest, em, labels, fractions);
  if (outer) return normalizeLatex(outer.text).text;
}

export interface PositionedEquation<T extends EquationGlyph = EquationGlyph> {
  text: string;
  runs: T[];
  rules?: MathRule[];
  layout?: true;
  scripts: boolean;
  blank?: true;
}

export function placedEquation<T extends EquationGlyph>(runs: T[], rules: MathRule[], structured: boolean): PositionedEquation<T> | undefined {
  if (!runs.length || runs.length > 256) return;
  if (structured && !rules.length && runs.some(isParenPiece)) return;
  if (structured && (rules.length || runs.some(g => /^[∑∫⋃ˆ⎧]$/u.test(g.text)))) {
    const math = equationLayout(runs, rules);
    if (math) return { text: '$' + math + '$', runs, rules, layout: true, scripts: /[_^]/u.test(math) };
    if (rules.length || runs.some(g => g.text === hat || g.text === '⎧' || g.y !== runs[0]!.y)) return;
  }
  if (structured && runs.some(g => /\p{Script=Han}/u.test(g.text)) && runs.every(g =>
    g.height === runs[0]!.height && /^[\p{Script=Han}a-zA-Z0-9，。 、]+$/u.test(g.text))) {
    const lines = new Map<number, typeof runs>();
    for (const g of runs) {
      const row = lines.get(g.y) ?? [];
      row.push(g);
      lines.set(g.y, row);
    }
    if (lines.size > 1) {
      const rows = [...lines.values()].sort((a, b) => a[0]!.y - b[0]!.y);
      for (const row of rows) row.sort((a, b) => a.x - b.x);
      const { height, x } = rows[0]![0]!;
      if (rows.some((row, i) => Math.abs(row[0]!.x - x) > height / 8
        || i > 0 && row[0]!.y - rows[i - 1]![0]!.y < height || row.some((g, k) => k > 0 && row[k - 1]!.x === g.x))) return;
      return { text: rows.map(row => row.map(g => g.text).join('')).join('\n'), runs, scripts: false };
    }
  }
  runs.sort((a, b) => a.x - b.x);
  const base = runs.reduce((a, b) => b.height > a.height ? b : a);
  let text = '', scripts = false;
  for (const [i, run] of runs.entries()) {
    if (i > 0 && runs[i - 1]!.x === run.x) return;
    if (run.y === base.y) text += run.text;
    else {
      const offset = (run.y - base.y) / base.height;
      if (!i || run.height >= base.height * 0.85 || Math.abs(offset) < 0.12 || Math.abs(offset) > 0.75) return;
      const tag = offset > 0 ? 'sub' : 'sup';
      scripts = true;
      const end = '</' + tag + '>';
      text = (text.endsWith(end) ? text.slice(0, -end.length) : text + '<' + tag + '>') + run.text + end;
    }
  }
  if (text.trim()) return { text, scripts, runs };
}
