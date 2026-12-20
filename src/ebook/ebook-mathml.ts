import type { DefaultTreeAdapterMap } from 'parse5';
import { UNKNOWN_SYMBOL } from '../font/symbol-maps.js';
import { mathGap, type MathGap } from '../office/office-math-gaps.js';
import { ACCENTS, DELIMITERS, GROUP_CHARACTERS } from '../office/office-math-marks.js';
import { escapeLatexText, latexText, mathFence, MATH_FUNCTIONS, normalizeLatex, rootIndex, scriptBase,
  wrapMathFont, type MathFontCommand } from '../office/office-math-latex.js';

type Element = DefaultTreeAdapterMap['element'];
type Child = DefaultTreeAdapterMap['childNode'];
type Reading = { text: string; incomplete: boolean; alternative?: true };

const fonts = new Map<string, MathFontCommand>([
  ['bold', 'mathbf'], ['double-struck', 'mathbb'], ['script', 'mathcal'], ['fraktur', 'mathfrak'],
  ['sans-serif', 'mathsf'], ['monospace', 'mathtt'], ['bold-italic', 'boldsymbol'],
]);
const prop = (node: Element, key: string) => node.attrs.find(a => a.name === key)?.value;
const children = (node: Element) => node.childNodes.filter(c => 'tagName' in c || 'value' in c && !!c.value.trim());
const token = (node: Element) => node.childNodes.map(c => 'value' in c ? c.value : '').join('').replace(/\s+/gu, ' ').trim();
const skipped = new Set(['annotation', 'annotation-xml', 'mphantom', 'script', 'style', 'template']);
const functionCommand = (s: string) => MATH_FUNCTIONS.has(s) ? '\\' + s + ' ' : undefined;

function mathVariant(node: Element): string | undefined {
  const direct = prop(node, 'mathvariant');
  if (direct) return direct;
  for (let p = node.parentNode; p && 'tagName' in p; p = p.parentNode) {
    if (p.tagName === 'mstyle' || p.tagName === 'math') {
      const variant = prop(p, 'mathvariant');
      if (variant || p.tagName === 'math') return variant;
    }
  }
}

function operator(t: string) {
  if (t === '\u2061') return ''; // function application
  if (t === '\u2062') return '\\,';
  if (t === '\u2063') return ',';
  if (t === '\u2064') return '+';
  return functionCommand(t) ?? latexText(t);
}

// Project a single presentation branch. Alternatives are kept in the
// original MathML. Unknown constructs remain visibly qualified.
export function readMathML(root: Element): Reading {
  let incomplete = false;
  const gap = (kind: MathGap) => { incomplete = true; return mathGap(kind); };
  const cache = new WeakMap<Child, string>();
  function render(node: Child): string {
    const known = cache.get(node);
    if (known !== undefined) return known;
    const text = body(node);
    cache.set(node, text);
    return text;
  }
  function body(node: Child): string {
    if ('value' in node) return latexText(node.value.trim());
    if (!('tagName' in node) || skipped.has(node.tagName)) return '';
    const tag = node.tagName;
    if (tag === 'mspace') return '\\,';
    if (tag === 'mglyph') {
      const alt = prop(node, 'alt')?.trim();
      incomplete = true;
      return alt ? '\\text{' + escapeLatexText(alt) + '}' : gap('unknown symbol');
    }
    if (/^(?:mi|mn|mo|mtext|ms)$/u.test(tag) && !node.childNodes.some(c => 'tagName' in c)) {
      const t = token(node);
      if (!t) return '';
      if (t === UNKNOWN_SYMBOL) return gap('unknown symbol');
      if (tag === 'mo') return operator(t);
      if (tag === 'ms') return '\\text{' + escapeLatexText((prop(node, 'lquote') ?? '"') + t + (prop(node, 'rquote') ?? '"')) + '}';
      if (tag === 'mtext') return '\\text{' + escapeLatexText(t) + '}';
      const variant = mathVariant(node);
      const font = variant && fonts.get(variant);
      const body = latexText(t, { upright: variant === 'normal', enclosing: font ? [font] : [] });
      return font ? wrapMathFont(body, [font]) : tag === 'mi' && !variant ? functionCommand(t) ?? body : body;
    }
    const kids = children(node);
    if (tag === 'semantics') {
      const primary = kids[0];
      return primary && 'tagName' in primary && !skipped.has(primary.tagName) ? render(primary) : gap('unknown layout');
    }
    if (tag === 'maction') {
      const selection = prop(node, 'actiontype') === 'toggle' ? Number(prop(node, 'selection') ?? '1') : 1;
      const branch = kids[selection - 1];
      incomplete = true;
      return branch ? render(branch) : gap('missing term');
    }
    if (tag === 'mtable') {
      const rows: string[][] = [];
      for (const tr of kids) {
        if (!('tagName' in tr) || tr.tagName !== 'mtr') return gap('unknown layout') + kids.map(render).join(' ');
        const cells: string[] = [];
        for (const td of children(tr)) {
          if (!('tagName' in td) || td.tagName !== 'mtd') return gap('unknown layout') + kids.map(render).join(' ');
          if ((prop(td, 'columnspan') ?? '1') !== '1' || (prop(td, 'rowspan') ?? '1') !== '1') {
            return gap('unknown layout') + kids.map(render).join(' ');
          }
          cells.push(render(td));
        }
        rows.push(cells);
      }
      if (!rows.length) return gap('missing row');
      if (!rows[0]!.length || rows.some(row => row.length !== rows[0]!.length)) {
        return gap('unknown layout') + rows.map(row => row.join(' · ')).join(' / ');
      }
      return '\\begin{matrix}' + rows.map(row => row.join('&')).join('\\\\') + '\\end{matrix}';
    }
    if (tag === 'mmultiscripts') {
      const base = kids[0] && render(kids[0]) || gap('missing base');
      let before = '', after = '', pre = false;
      const placeholder = (n: Child) => 'tagName' in n && n.tagName === 'none';
      for (let i = 1; i < kids.length; i++) {
        const sub = kids[i]!;
        if ('tagName' in sub && sub.tagName === 'mprescripts') {
          if (pre) return gap('unknown layout') + kids.map(render).join(' ');
          pre = true;
          continue;
        }
        const sup = kids[++i];
        const pair = (placeholder(sub) ? '' : '_{' + (render(sub) || gap('missing subscript')) + '}')
          + (sup && placeholder(sup) ? '' : '^{' + (sup && render(sup) || gap('missing superscript')) + '}');
        if (pre) before = '{}' + pair + before;
        else after += (after ? '{}' : '') + pair;
      }
      return before + scriptBase(base) + after;
    }
    const parts = kids.map(render);
    const slot = (i: number, kind: MathGap = 'missing term') => parts[i] || gap(kind);
    const tail = (from: number) => parts.length > from ? gap('extra terms') + parts.slice(from).join(' ') : '';
    if (tag === 'mfrac') {
      const a = slot(0, 'missing numerator'), b = slot(1, 'missing denominator');
      const thickness = prop(node, 'linethickness');
      if (thickness && /^0(?:\.0+)?(?:[a-z]+|%)?$/iu.test(thickness.trim())) {
        return '\\substack{' + a + '\\\\' + b + '}' + tail(2);
      }
      return '\\frac{' + a + '}{' + b + '}' + tail(2);
    }
    if (tag === 'msqrt') return '\\sqrt{' + (parts.join('') || gap('missing term')) + '}';
    if (tag === 'mroot') return '\\sqrt' + rootIndex(slot(1, 'missing index')) + '{' + slot(0) + '}' + tail(2);
    if (tag === 'mfenced') {
      const left = DELIMITERS.get(prop(node, 'open') ?? '('), right = DELIMITERS.get(prop(node, 'close') ?? ')');
      const separators = Array.from((prop(node, 'separators') ?? ',').replace(/\s+/gu, ''));
      const body = parts.map((p, i) => (i ? operator(separators[Math.min(i - 1, separators.length - 1)] ?? '') : '') + p).join('');
      if (!left || !right) return gap('unknown delimiter') + body;
      return mathFence(left, body, right);
    }
    if (/^(?:msub|msup|msubsup|mover|munder|munderover)$/u.test(tag)) {
      const base = slot(0, 'missing base'), lower = tag.includes('sub') || tag.includes('under');
      const upper = tag.includes('sup') || tag.includes('over');
      const mark = kids[1], nucleus = kids[0];
      if ((tag === 'mover' || tag === 'munder') && mark && 'tagName' in mark && mark.tagName === 'mo') {
        const symbol = token(mark);
        const grouped = GROUP_CHARACTERS.get(symbol + (lower ? ':bot' : ':top'));
        const cmd = grouped ?? (lower ? /^[¯_̲]$/u.test(symbol) ? 'underline' : undefined : ACCENTS.get(symbol));
        if (cmd) return '\\' + cmd + '{' + base + '}' + tail(2);
      }
      const sub = lower && slot(1, 'missing subscript'), sup = upper && slot(lower ? 2 : 1, 'missing superscript');
      const large = nucleus && 'tagName' in nucleus && /^(?:[∫∑∏∐⋂⋃⋀⋁∮∬∭]|lim|max|min)$/u.test(token(nucleus));
      const extra = tail(lower && upper ? 3 : 2);
      if (!large && (tag === 'mover' || tag === 'munder' || tag === 'munderover')) {
        const below = sub ? '\\underset{' + sub + '}{' + base + '}' : base;
        return (sup ? '\\overset{' + sup + '}{' + below + '}' : below) + extra;
      }
      return (large ? base.trim().replace(/\{\}$/u, '') : scriptBase(base))
        + (sub ? '_{' + sub + '}' : '') + (sup ? '^{' + sup + '}' : '') + extra;
    }
    if (tag === 'mrow' || tag === 'math' || tag === 'mtd' || tag === 'mstyle' || tag === 'mpadded') return parts.join('');
    if (tag === 'menclose' && prop(node, 'notation') === 'box') return '\\boxed{' + parts.join('') + '}';
    if (tag === 'mtr') return parts.join(' · ');
    return gap('unknown layout') + parts.join(' ');
  }
  const value = render(root).trim() || gap('empty formula');
  if (value.includes(mathGap('unknown symbol'))) incomplete = true;
  const alt = (prop(root, 'alttext') || prop(root, 'aria-label'))?.replace(/\s+/gu, ' ').trim();
  if (incomplete && alt) return { text: alt.replace(/\p{Co}/gu, UNKNOWN_SYMBOL), incomplete, alternative: true };
  const normalized = normalizeLatex(value).text || gap('empty formula');
  return { text: normalized, incomplete };
}
