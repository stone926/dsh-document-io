import { mathGap, type MathGap } from '../office/office-math-gaps.js';
import { latexText, MATH_FUNCTIONS, mathFence, rootIndex, scriptBase } from '../office/office-math-latex.js';
import type { MtefReader, Node } from './word-mtef-reader.js';

const pointSpaceCode = 0xef08;
const spaces: Record<number, string> = { 0xef02: '\\,', 0xef03: '\\:', 0xef04: '\\mspace{6mu}', 0xef05: '\\quad ', 0xef06: '\\qquad ', 0xef07: '\\!', [pointSpaceCode]: '', 0xef22: '\\!' };
const v3Spaces: Record<number, string> = {
  0xeb01: '', 0xeb02: '\\,', 0xeb04: '\\:', 0xeb05: '\\quad ', 0xeb08: '\\ ',
};
const accents: Record<number, string> = { 2: 'dot', 3: 'ddot', 4: 'dddot', 8: 'tilde', 9: 'hat', 10: 'not', 11: 'overrightarrow', 12: 'overleftarrow',
  13: 'overleftrightarrow', 17: 'overline', 24: 'ddddot', 29: 'underline' };
const masks: Record<number, number> = { 9: 0x33, 10: 1, 11: 7, 12: 1, 13: 1, 14: 63, 15: 0x17f, 23: 0x71, 24: 1, 25: 1, 27: 1, 28: 1, 29: 1, 31: 15, 32: 0, 33: 0, 34: 0, 37: 31 };
const fences = [['\\langle', '\\rangle'], ['(', ')'], ['\\{', '\\}'], ['[', ']'], ['|', '|'], ['\\Vert', '\\Vert'], ['\\lfloor', '\\rfloor'], ['\\lceil', '\\rceil'], ['⟦', '⟧']] as const;

const suffix = (value: string, script: string) => value ? script + '{' + value + '}' : '';
const wrap = (macro: string, value: string) => '\\' + macro + '{' + value + '}';
function harpoon(side: 'over' | 'under', dir: 'left' | 'right' | 'leftright', base: string) {
  const arrow = dir === 'left' ? '\\leftharpoonup' : dir === 'right' ? '\\rightharpoonup' : '\\rightleftharpoons';
  return wrap(side + 'set', arrow) + '{' + base + '}';
}

const isFunctionChar = (n: Node): n is Extract<Node, { tag: 'char' }> & { code: number } => n.tag === 'char' && n.face === 2 && !n.embellishments.length && n.code !== null && /[\p{L}\p{N}]/u.test(String.fromCharCode(n.code));
const isPointSpace = (node: Node | undefined) => node?.tag === 'char' && node.code === pointSpaceCode && !node.embellishments.length;
const isAttachedScript = (node: Node) => node.tag === 'template' && [27, 28, 29].includes(node.selector) && !(node.variation & 1);
const pairedArrows: Record<string, string> = { '8594,8592': '\\rightleftarrows', '8592,8594': '\\leftrightarrows', '8640,8637': '\\rightleftharpoons', '8636,8641': '\\leftrightharpoons' };

export function renderMtef(nodes: Node[], reader: MtefReader): string {
  const unknown = (label: string, node: Node, gap: MathGap) => {
    reader.warn('MTEF_LATEX_PARTIAL', label, node.start ?? 0);
    return mathGap(gap);
  };
  function content(items: Node[]): string {
    const pieces: string[] = [];
    for (let i = 0; i < items.length; i++) {
      const item = items[i]!;
      if (item.tag === 'gap') {
        let end = i + 1;
        while (items[end]?.tag === 'gap') end++;
        const next = items[end];
        if (pieces.at(-1) && next && !isAttachedScript(next)) pieces.push(end === i + 1 ? '\\quad ' : '\\qquad ');
        i = end - 1;
      } else if (isPointSpace(item)) {
        let end = i + 1;
        while (isPointSpace(items[end])) end++;
        const next = items[end], width = end - i;
        if (width > 1 && pieces.at(-1) && next && !isAttachedScript(next)) {
          pieces.push(`\\hspace{${width}bp}`);
          reader.sourceSpacing.push({ start: item.start, end: items[end - 1]!.end, widthBp: width, basis: 'MTCode EF08' });
        }
        i = end - 1;
      } else if (isFunctionChar(item)) {
        let end = i + 1, name = String.fromCharCode(item.code);
        for (; end < items.length; end++) {
          const next = items[end]!;
          if (!isFunctionChar(next) || next.functionStart) break;
          name += String.fromCharCode(next.code);
        }
        if (MATH_FUNCTIONS.has(name)) {
          pieces.push('\\' + name + '{}');
          reader.sourceFunctions.push({ name, start: item.start, end: items[end - 1]!.end, basis: 'MTEF fnFUNCTION=2' });
        } else for (let j = i; j < end; j++) pieces.push(render(items[j]!));
        i = end - 1;
      } else if (isAttachedScript(item)) {
        while (pieces.length && !pieces.at(-1)) pieces.pop();
        const base = pieces.pop() ?? '';
        pieces.push((base === ')' ? base : scriptBase(base)) + render(item));
      } else pieces.push(render(item));
    }
    const joined: string[] = [];
    let previous = '';
    for (const piece of pieces) {
      if (!piece) continue;
      if (/^[A-Za-z\u0080-\u{10ffff}]/u.test(piece) && /(?<!\\)(?:\\\\)*\\[a-zA-Z]+$/.test(previous)) joined.push('{}');
      joined.push(piece); previous = piece;
    }
    return joined.join('');
  }

  function render(node: Node): string {
    if (node.tag === 'gap') return '';
    if (node.tag === 'unknown') return mathGap(node.gap);
    if (node.tag === 'line') return content(node.children);
    if (node.tag === 'char') {
      const code = node.code;
      let value: string;
      if (node.legacySpace && code !== null) {
        value = reader.version === 3 ? v3Spaces[code]! : spaces[0xef04]!;
        reader.sourceSpacing.push({ start: node.start, end: node.end, typeface: node.face,
          basis: 'MTEF v' + reader.version + ' ' + code.toString(16).toUpperCase() });
      } else if (reader.version === 5 && node.face === 24 && code === 0xef01 && node.fontPosition === null && !node.functionStart && !node.embellishments.length) {
        value = '';
        reader.sourceSpacing.push({ start: node.start, end: node.end, typeface: node.face, basis: 'MTEF v5 fnSPACE EF01' });
      } else if (reader.version === 5 && (node.face === 23 || node.face === 24) && code === 0xef00 && node.fontPosition === null && !node.functionStart && !node.embellishments.length) {
        value = '';
        reader.sourceSpacing.push({ start: node.start, end: node.end, typeface: node.face, basis: 'MTEF v5 alignment/zero-width EF00' });
      } else if (reader.version === 5 && code === 0xe98f && node.face === 11
        && (node.fontPosition === null || node.fontPosition === 0x67) && !node.functionStart) {
        value = '\\centerdot{}';
        reader.characterMappings.push({ start: node.start, end: node.end, typeface: node.face,
          fontPosition: node.fontPosition, basis: 'MTCode E98F medium dot operator', value });
      } else if (node.fontCharacter !== undefined) {
        value = latexText(node.fontCharacter);
        if (/^\\[a-z]+$/i.test(value)) value += '{}';
      }
      else if (code === 0xec07 || code === 0xec08) value = '|';
      else if (code === 0xec09 || code === 0xec0a) value = '\\Vert{}';
      else if (code !== null && spaces[code] !== undefined) value = spaces[code]!;
      else if (code === null || code >= 0xd800 && code <= 0xf8ff || code < 32) {
        const field = code !== null ? (reader.version === 5 ? 'MTCode 0x' : 'character code 0x') + code.toString(16).toUpperCase().padStart(4, '0')
          : node.fontPosition === null ? 'character without a usable code' : 'font position 0x' + node.fontPosition.toString(16).toUpperCase();
        value = unknown('MTEF ' + field, node, 'unknown symbol');
      }
      else {
        const c = String.fromCharCode(code);
        const upright = node.face === 1 || node.face === 2;
        value = latexText(c, { upright });
        if (/^\\[a-z]+$/i.test(value)) value += '{}';
        if (node.face === 7) value = wrap('boldsymbol', value);
      }
      for (const accent of node.embellishments) {
        const n = accent.tag === 'embellishment' ? accent.value : undefined;
        if (n === 5 || n === 6 || n === 18) value = scriptBase(value) + '^{' + '\\prime'.repeat(n === 5 ? 1 : n === 6 ? 2 : 3) + '}';
        else if (n === 14 || n === 15) value = harpoon('over', n === 14 ? 'right' : 'left', value);
        else if (n !== undefined && accents[n]) value = wrap(accents[n]!, value);
        else value += unknown('MTEF embellishment ' + (n ?? 'None'), accent, 'unknown accent');
      }
      return value;
    }
    if (node.tag === 'pile') {
      const trailing = node.children.at(-1);
      if (reader.version === 3 && node.children.length === 2 && trailing?.tag === 'line' && !trailing.children.length
        && node.children[0]?.tag === 'line' && node.children[0].children.length) {
        reader.layoutNotes.push('A final empty line after a single equation was omitted from the pile layout.');
        return render(node.children[0]);
      }
      return '\\begin{gathered}' + node.children.map(render).join('\\\\') + '\\end{gathered}';
    }
    if (node.tag === 'cases') {
      const rows = node.rows.map(([value, condition]) => render(value) + ' & ' + render(condition));
      return '\\begin{cases}' + rows.join('\\\\') + '\\end{cases}';
    }
    if (node.tag === 'matrix') {
      const cells = node.children.map(render);
      if (!node.rows || !node.columns || cells.length !== node.rows * node.columns) return unknown(`MTEF matrix dimensions ${node.rows}x${node.columns}, ${cells.length} cells`, node, 'unknown layout') + '{' + cells.join(' ; ') + '}';
      const rows = Array.from({ length: node.rows }, (_, row) => cells.slice(row * node.columns, (row + 1) * node.columns).join(' & '));
      return '\\begin{matrix}' + rows.join('\\\\') + '\\end{matrix}';
    }
    if (node.tag !== 'template') return unknown('MTEF detached embellishment', node, 'unknown accent');
    const { selector: s, variation: v, options, children } = node, values = children.map(render);
    const slot = (i: number) => values[i] ?? unknown('MTEF missing slot ' + i, node,
      s === 11 ? i === 0 ? 'missing numerator' : 'missing denominator' : 'missing term');
    const opt = (i: number) => values[i] ?? '';
    const extra = (n: number) => values.length > n ? unknown('MTEF extra template slots', node, 'extra terms') + '{' + values.slice(n).join(' ; ') + '}' : '';
    const partial = (reason: string, gap: MathGap = 'unknown layout') => unknown(reason, node, gap) + '{' + values.join(' ; ') + '}';
    if (options > (s <= 9 ? 2 : s === 15 ? 1 : 0)) return partial(`MTEF template ${s} unsupported options ${options}`);
    const mask = s < 9 ? 3 : s >= 16 && s <= 22 ? 0x70 : masks[s];
    if (mask !== undefined && v & ~mask) return partial(`MTEF template ${s} unsupported variation ${v}`);
    if (s <= 9) {
      const left = s === 9 ? '()[]'[v & 3]! : v & 1 ? fences[s]![0] : '.';
      const right = s === 9 ? '()[]'[v >> 4 & 3]! : v & 2 ? fences[s]![1] : '.';
      return mathFence(left, slot(0), right) + extra(3);
    }
    if (s === 10) return '\\sqrt' + (v & 1 ? rootIndex(slot(1)) : '') + '{' + slot(0) + '}' + extra(2);
    if (s === 11) return `\\frac{${slot(0)}}{${slot(1)}}` + extra(2);
    if (s === 12 || s === 13) {
      const macro = s === 12 ? 'underline' : 'overline', once = wrap(macro, slot(0));
      return (v & 1 ? wrap(macro, once) : once) + extra(1);
    }
    if (s === 14) {
      let arrow = (v & 48) === 48 ? '\\leftrightarrow' : v & 16 ? '\\leftarrow' : '\\rightarrow';
      if (v & 3) {
        const glyphs = children.slice(2).flatMap(n => n.tag === 'char' ? [n.code] : []);
        if (!pairedArrows[glyphs.join(',')]) return partial('MTEF paired arrow ' + v, 'unknown operator');
        arrow = pairedArrows[glyphs.join(',')]!;
      }
      if (v & 8) arrow = wrap('underset', opt(1)) + '{' + arrow + '}';
      if (v & 4) arrow = wrap('overset', opt(0)) + '{' + arrow + '}';
      return arrow + extra(v & 3 ? 4 : 3);
    }
    if (s >= 15 && s <= 22) {
      let operator = ['\\int', '\\sum', '\\prod', '\\coprod', '\\bigcup', '\\bigcap'][s - 15] ?? opt(3);
      if (s === 15) {
        const count = v & 3, loop = v & 12;
        if (loop >= 8 && count > 1) return partial('MTEF oriented integral multiplicity ' + count, 'unknown operator');
        operator = loop >= 8 ? (loop === 8 ? '∲' : '∳') : (loop === 4 ? ['\\oint','\\oint','∯','∰'] : ['\\int','\\int','\\iint','\\iiint'])[count]!;
      }
      if ((s === 21 || s === 22) && (opt(1) || opt(2))) {
        // A character terminator before a script would take the limit itself.
        const command = /^(\\[a-zA-Z]+)(?:\{\})?$/.exec(operator);
        operator = command?.[1] ?? scriptBase(operator);
      }
      const signs = reader.version === 3 && s === 15 ? v & 3 : 1;
      return operator + suffix(opt(1), '_') + suffix(opt(2), '^') + ' ' + slot(0) + extra(3 + signs);
    }
    if (s === 23) return scriptBase(slot(0)) + suffix(opt(1), '_') + suffix(opt(2), '^') + extra(3);
    if (s >= 27 && s <= 29) return (v & 1 ? '{}' : '') + suffix(opt(0), '_') + suffix(opt(1), '^') + extra(2);
    if (s === 24) return wrap(v & 1 ? 'overbrace' : 'underbrace', slot(0)) + (v & 1 ? '^{' : '_{') + opt(1) + '}' + extra(3);
    const glyph = children[1]?.tag === 'char' ? children[1].code : null;
    if (s === 34) return glyph === 0x2322 ? '\\overset{\\frown}{' + slot(0) + '}' + extra(2) : partial('MTEF arc glyph is unverified', 'unknown accent');
    if ([31,32,33].includes(s)) {
      const dir = (v & 3) === 1 ? 'left' : (v & 3) === 3 ? 'leftright' : 'right';
      const side = v & 4 ? 'under' : 'over';
      if (s === 31 && v & 8) {
        return harpoon(side, dir, slot(0)) + extra(children.length === 2 && glyph !== null && [0x20d0, 0x20d1, 0x20ec, 0x20ed].includes(glyph) ? 2 : 1);
      }
      const macro = s === 31 ? side + dir + 'arrow' : s === 32 ? 'widetilde' : 'widehat';
      return wrap(macro, slot(0)) + extra(children.length === 2 && glyph !== null && [0x20d6,0x20d7,0x20e1,0x302,0x303].includes(glyph) ? 2 : 1);
    }
    if (s === 37) {
      if (v === 0 || v === 30) return (v ? '\\boxed' : '') + '{' + slot(0) + '}' + extra(1);
      return partial('MTEF partial/rounded box ' + v, 'unknown format');
    }
    return partial(`MTEF template ${s} variation ${v}`);
  }
  return content(nodes);
}
