import { latexText, normalizeLatex } from './office-math-latex.js';
import { inlineFormula } from './formula-reading.js';
import type { EmfWord } from './office-emf-reading.js';
import type { EmfRecord } from './office-emf-records.js';

type Point = { x: number; y: number };
type Stroke = { points: Point[]; width: number; pos: number };
type Atom = EmfWord & { tex?: true };
type Rule = { x: number; right: number; y: number; width: number; root?: Point[] };

export function emfStroke(records: EmfRecord[], start: number): Stroke | undefined {
  const pen = records[start - 2], select = records[start - 1];
  if (pen?.type !== 38 || pen.raw.length !== 28 || pen.raw.readUInt32LE(12) !== 0
    || select?.type !== 37 || select.raw.length !== 12 || select.raw.readUInt32LE(8) !== pen.raw.readUInt32LE(8)) return;
  const width = pen.raw.readInt32LE(16);
  if (width < 1) return;
  const points: Point[] = [];
  for (let i = start; i < records.length; i++) {
    const { type, raw } = records[i]!;
    if (type !== (i === start ? 27 : 54)) break;
    if (raw.length !== 16 || points.length >= 4) return;
    points.push({ x: raw.readInt32LE(8), y: raw.readInt32LE(12) });
  }
  if (points.length === 2 || points.length === 4) return { points, width, pos: records[start]!.pos };
}

function fractionRules(strokes: Stroke[], em: number) {
  const bars: Rule[] = [], roots: Point[][] = [];
  for (const { points, width } of strokes) {
    if (width > .12 * em) return;
    const [first, last] = points as [Point, Point];
    if (points.length === 2) {
      if (first.y !== last.y || last.x - first.x < .23 * em || last.x - first.x > 24 * em) return;
      bars.push({ x: first.x, right: last.x, y: first.y, width });
    } else {
      const [a, b, c, d] = points as [Point, Point, Point, Point];
      if (!(a.x < b.x && b.x < c.x && c.x < d.x && d.y < b.y && b.y < a.y && a.y < c.y)
        || c.y - d.y < em || d.x - a.x > 2 * em) return;
      roots.push(points);
    }
  }
  for (const root of roots) {
    const end = root[3]!;
    const [over, extra] = bars.filter(r => r.x === end.x && r.y === end.y);
    if (!over || extra || over.root) return;
    const [inside, more] = bars.filter(r => r.y > end.y + .5 * em && r.y < root[2]!.y - .5 * em
      && Math.abs(r.x - end.x) <= .14 * em && Math.abs(r.right - over.right) <= .14 * em);
    if (!inside || more || inside.root) return;
    inside.root = root;
    bars.splice(bars.indexOf(over), 1);
  }
  return bars.sort((a, b) => (a.right - a.x) - (b.right - b.x));
}

const script = /<(sub|sup)>([+＋−－a-zA-Z0-9-]+)<\/\1>/gu;
const mathematical = /^[a-zA-Z\d\u0391-\u03c9=＝()'.+×%−－·/ -]+$/u;

function expression(value: string) {
  let result = '', start = 0;
  for (const tag of value.matchAll(script)) {
    const before = value.slice(start, tag.index);
    if (!mathematical.test(before)) return;
    result += latexText(before) + (tag[1] === 'sub' ? '_' : '^') + '{' + latexText(tag[2]!) + '}';
    start = tag.index + tag[0].length;
  }
  const tail = value.slice(start);
  if (tail && !mathematical.test(tail)) return;
  return result + latexText(tail);
}

function operand(atoms: Atom[], bar: Rule, em: number) {
  if (!atoms.length || atoms.some(a => a.y !== atoms[0]!.y)) return;
  atoms.sort((a, b) => a.x - b.x);
  const x = atoms[0]!.x, right = atoms.at(-1)!.right;
  if (x < bar.x - .08 * em || right > bar.right + .08 * em || Math.abs(x + right - bar.x - bar.right) > .25 * em) return;
  let text = '';
  for (const [i, a] of atoms.entries()) {
    if (i && Math.abs(a.x - atoms[i - 1]!.right) > .15 * em) return;
    const term = a.tex ? a.value : expression(a.value);
    if (!term) return;
    text += term;
  }
  if (/[\p{L}\d]/u.test(text)) return text;
}

// Start with the innermost rule. Its two centred operands become one
// atom at the unique adjacent writing baseline, available to a wider
// fraction. Reject underlines, crossings and ties rather than create an
// additional text row from part of an equation.
function reduceFraction(atoms: Set<Atom>, rule: Rule, em: number) {
  const above: Atom[] = [], below: Atom[] = [], levels = new Set<number>();
  for (const item of atoms) {
    const y = (item.y - rule.y) / em, x = (item.x + item.right) / 2;
    if (x < rule.x || x > rule.right) {
      if (y >= .18 && y <= .55 && Math.min(Math.abs(item.right - rule.x), Math.abs(item.x - rule.right)) <= 2 * em) levels.add(item.y);
    } else if (y > -1.1 && y < 1.5) {
      if (y < -.08) above.push(item);
      else if (y > .65) below.push(item);
      else return false;
    }
  }
  const [y] = levels, a = operand(above, rule, em), b = operand(below, rule, em);
  if (levels.size !== 1 || y === undefined || !a || !b) return false;
  let value = '\\frac{' + a + '}{' + b + '}';
  if (rule.root) {
    if (rule.root[3]!.y >= above[0]!.y - em * .5 || rule.root[2]!.y <= below[0]!.y) return false;
    value = '\\sqrt{' + value + '}';
  }
  for (const item of above.concat(below)) atoms.delete(item);
  atoms.add({ x: rule.root?.[0]?.x ?? rule.x, y, right: rule.right, height: em, value, tex: true, pos: above[0]!.pos });
  return true;
}

function formulaRow(atoms: Atom[], em: number) {
  const output: string[] = [];
  let math = '', last: Atom | undefined;
  const flush = () => {
    if (math) output.push(inlineFormula(normalizeLatex(math).text));
    math = '';
  };
  for (const atom of atoms.sort((a, b) => a.x - b.x)) {
    if (last && atom.x < last.right - em * .1) return;
    if (atom.tex) math += atom.value;
    else {
      const value = atom.value.trim();
      const attached = /^(.+[\p{Script=Han}])([\u0391-\u03c9])$/u.exec(value);
      const term = expression(attached?.[2] ?? value);
      if (attached) { flush(); output.push(attached[1]!); }
      if (term) math += term;
      else {
        if (!/[\p{Script=Han}，。、；：！？（）]/u.test(value)) return;
        flush();
        output.push(value);
      }
    }
    last = atom;
  }
  flush();
  return output.join('').replace(/（\$(\d+)\$）/gu, '（$1）');
}

export function measuredParagraphs(words: EmfWord[], strokes: Stroke[]) {
  const atoms = new Set<Atom>(words.filter(w => w.value.trim()));
  const em = atoms.values().next().value?.height;
  if (!em || atoms.size > 512 || !strokes.length || strokes.length > 48
    || [...atoms].some(item => item.underline || item.height !== em)) return;
  const rules = fractionRules(strokes, em);
  if (!rules?.length || !rules.every(rule => reduceFraction(atoms, rule, em))) return;
  const lines: string[] = [];
  const levels = [...new Set([...atoms].map(a => a.y))].sort((a, b) => a - b);
  if (levels.length > 48 || levels.some((y, i) => i && y - levels[i - 1]! < .95 * em)) return;
  for (const y of levels) {
    const line = formulaRow([...atoms].filter(atom => atom.y === y), em);
    if (!line) return;
    lines.push(line);
  }
  const text = lines.join('\n');
  if (text.length <= 8192) return { text, rules: strokes.map(p => p.pos) };
}
