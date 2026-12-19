import { latexText, mathFence, rootIndex } from '../office/office-math-latex.js';
import { EQ_DIGIT, EqUnsupported } from './word-eq-parser.js';
import type { EqCommand, EqLiteral, EqNode, EqOption } from './word-eq-parser.js';
import { hasNonspace, isWordSpace, stripWordSpace } from './word-text-space.js';

type EqStyle = Record<string, unknown>;
export type EqStyles = readonly (EqStyle | undefined)[];

const ARRAY_ALIGNMENTS = ['al', 'ac', 'ar'];
const ARRAY_NUMBERS = ['co', 'vs', 'hs'];
const BRACKET_OPTIONS = ['lc', 'rc', 'bc'];
const BRACKET_CHARACTERS = new Set(['(', ')', '[', ']', '{', '}', '|', ' ']);
const MATCHING_BRACKETS = new Map([['(', ')'], ['[', ']'], ['{', '}']]);
const TEX_DELIMITERS = new Map([[' ', '.'], ['{', '\\{'], ['}', '\\}']]);

function literal(nodes: readonly EqNode[]): string | undefined {
  const parts: string[] = [];
  for (const node of nodes) {
    if (node.kind !== 'literal') return undefined;
    parts.push(node.characters.join(''));
  }
  return stripWordSpace(parts.join(''));
}

function singleOption(options: readonly EqOption[], name: string): boolean {
  return options.length === 1 && options[0]![0] === name && options[0]![1] === undefined;
}

function unsupported(message: string): never {
  throw new EqUnsupported('EQ_PATTERN_UNSUPPORTED', message, 0);
}

export function eqScript(style: EqStyle | undefined): unknown {
  return style?.vertAlign === undefined ? 'baseline' : style.vertAlign;
}

export function eqDisplaced(style: EqStyle | undefined): boolean {
  const value = style?.position;
  return value !== undefined && value !== null && value !== 0 && value !== '0' && value !== 'None' && value !== '';
}

function sourceScript(nodes: readonly EqNode[], styles: EqStyles): unknown {
  const found = new Set<unknown>();
  for (const node of nodes) {
    if (node.kind !== 'literal') return undefined;
    for (const [index, char] of node.characters.entries()) {
      if (!isWordSpace(char)) found.add(eqScript(styles[node.positions[index]!]));
    }
  }
  return found.size === 1 ? found.values().next().value : undefined;
}

function optionNumber(value: string | undefined, minimum: number): number | undefined {
  if (value === undefined || value.length > 6) return undefined;
  const chars = Array.from(value);
  if (chars.length > 3) return undefined;
  const negative = chars[0] === '-';
  let number = 0;
  for (const char of chars.slice(negative ? 1 : 0)) {
    const codePoint = char.codePointAt(0)!;
    let digitRunStart = codePoint;
    while (digitRunStart && EQ_DIGIT.test(String.fromCodePoint(digitRunStart - 1))) digitRunStart--;
    const digitValue = (codePoint - digitRunStart) % 10;
    number = 10 * number + digitValue;
  }
  if (negative) number = -number;
  return number >= minimum && number <= 127 ? number : undefined;
}

type Render = (nodes: readonly EqNode[]) => string;

function renderArray(options: readonly EqOption[], args: readonly EqNode[][], render: Render): string {
  const selected = new Map<string, number | undefined>();
  for (const [option, value] of options) {
    const alignment = ARRAY_ALIGNMENTS.includes(option);
    if (selected.has(option) || !alignment && !ARRAY_NUMBERS.includes(option)) {
      unsupported('EQ array options are unsupported or repeated.');
    }
    const number = alignment ? undefined : optionNumber(value, 0);
    if (alignment ? value !== undefined : number === undefined) unsupported('EQ array option requires a bounded source value.');
    selected.set(option, number);
  }
  if (ARRAY_ALIGNMENTS.filter(option => selected.has(option)).length > 1) unsupported('EQ array alignment options conflict.');
  const columns = selected.get('co') ?? 1;
  if (columns < 1 || args.length % columns || args.some(arg => literal(arg) === '')) {
    unsupported('EQ array requires nonempty cells and complete rows.');
  }
  const cells = args.map(render);
  const alignment = selected.has('al') ? 'l' : selected.has('ar') ? 'r' : 'c';
  const rows: string[] = [];
  for (let index = 0; index < cells.length; index += columns) rows.push(cells.slice(index, index + columns).join(' & '));
  return '\\begin{array}{' + alignment.repeat(columns) + '}' + rows.join(' \\\\ ') + '\\end{array}';
}

function renderBracket(options: readonly EqOption[], args: readonly EqNode[][], render: Render): string {
  const selected = new Map<string, string>();
  for (const [option, value] of options) {
    if (selected.has(option) || !BRACKET_OPTIONS.includes(option) || value === undefined || !BRACKET_CHARACTERS.has(value)) {
      unsupported('EQ bracket options or characters are outside the static profile.');
    }
    selected.set(option, value);
  }
  if (selected.has('bc') && selected.size !== 1) unsupported('EQ bracket options conflict.');
  if (selected.size && !selected.has('bc') && !(selected.has('lc') && selected.has('rc'))) {
    unsupported('A single-sided EQ bracket option requires verified defaults for the opposite side.');
  }
  const left = selected.get('lc') ?? selected.get('bc') ?? '(';
  const right = selected.get('rc') ?? MATCHING_BRACKETS.get(left) ?? left;
  return mathFence(TEX_DELIMITERS.get(left) ?? left, render(args[0]!), TEX_DELIMITERS.get(right) ?? right);
}

// An explicit circle and a baseline digit are often centered by lowering
// the glyph or raising the number slightly (Word positions are half-points).
// Keep true script styles, split digits and larger displacements distinct.
function circledNumber(base: EqNode[], overlay: EqNode[], styles: EqStyles) {
  const digit = literal(overlay);
  if (literal(base) !== '○' || !digit || !/^(?:[1-9]|1\d|20)$/u.test(digit)) return;
  const position = (nodes: EqNode[]) => {
    let shift: number | undefined;
    for (const n of nodes) {
      if (n.kind !== 'literal') return;
      for (const pos of n.positions) {
        const style = styles[pos];
        const value = eqDisplaced(style) ? Number(style?.position) : 0;
        if (eqScript(style) !== 'baseline' || !Number.isSafeInteger(value) || shift !== undefined && value !== shift) return;
        shift = value;
      }
    }
    return shift;
  };
  const circle = position(base), number = position(overlay);
  if (circle === undefined || number === undefined || circle > 0 || number < 0 || number - circle > 4) return;
  return String.fromCharCode(0x245f + Number(digit));
}

function renderOverstrike(options: readonly EqOption[], args: readonly EqNode[][], styles: EqStyles, render: Render): string | undefined {
  if (args.length !== 2) return undefined;
  const base = args[0]!, overlay = args[1]!;
  if (singleOption(options, 'al')) {
    const first = sourceScript(base, styles), second = sourceScript(overlay, styles);
    if (first === 'superscript' && second === 'subscript' || first === 'subscript' && second === 'superscript') {
      for (const node of [...base, ...overlay]) {
        if (node.kind === 'literal' && node.positions.some(position => eqDisplaced(styles[position]))) {
          unsupported('EQ script overstrike contains additional run displacement.');
        }
      }
      const superScript = first === 'superscript' ? base : overlay;
      const subScript = first === 'subscript' ? base : overlay;
      return '{}^{' + latexText(literal(superScript)!) + '}_{' + latexText(literal(subScript)!) + '}';
    }
  }
  if (options.length && !singleOption(options, 'ac')) return undefined;
  const circled = circledNumber(base, overlay, styles);
  if (circled) return circled;
  const accents = overlay.filter(node => node.kind !== 'literal' || hasNonspace(node.characters.join('')));
  const accent = accents[0];
  if (accents.length !== 1 || accent?.kind !== 's' || literal(base) === '') {
    unsupported('EQ overstrike has no verified script, circled number or raised arrow.');
  }
  if (accent.arguments.length !== 1 || literal(accent.arguments[0]!) !== '→' || accent.options.length !== 1) {
    unsupported('EQ overstrike accent is outside the raised-arrow profile.');
  }
  const [option, points] = accent.options[0]!;
  if (option !== 'up' || points !== undefined && optionNumber(points, 1) === undefined) {
    unsupported('EQ arrow must use a positive bounded upward offset.');
  }
  return '\\overrightarrow{' + render(base) + '}';
}

function renderCommand(node: EqCommand, styles: EqStyles, render: Render): string {
  const { kind, arguments: args, options } = node;
  const [first, second] = args;
  switch (kind) {
    case 's':
      // Without position switches a pair of EQ script elements is
      // stacked, in source order. Keep both attached to an empty base.
      if (!options.length && args.length === 2 && literal(first!) !== '' && literal(second!) !== '') {
        return '{}^{' + render(first!) + '}_{' + render(second!) + '}';
      }
      break;
    case 'f':
      if (!options.length && args.length === 2 && literal(first!) !== '' && literal(second!) !== '') {
        return '\\frac{' + render(first!) + '}{' + render(second!) + '}';
      }
      break;
    case 'r':
      if (!options.length && (args.length === 1 || args.length === 2)) {
        const body = (second ?? first)!;
        if (literal(body) === '') unsupported('Empty EQ radicand.');
        const index = second && literal(first!) !== '' ? rootIndex(render(first!)) : '';
        return '\\sqrt' + index + '{' + render(body) + '}';
      }
      break;
    case 'x':
      if (singleOption(options, 'to') && args.length === 1 && literal(first!) !== '') return '\\overline{' + render(first!) + '}';
      break;
    case 'a':
      return renderArray(options, args, render);
    case 'b':
      if (args.length === 1 && literal(first!) !== '') return renderBracket(options, args, render);
      break;
    case 'o': {
      const value = renderOverstrike(options, args, styles, render);
      if (value !== undefined) return value;
      break;
    }
  }
  return unsupported('EQ switch options or argument structure are outside the static profile: ' + kind);
}

function renderLiteral(node: EqLiteral, styles: EqStyles, result: string[]): void {
  const groups: { script: string; characters: string[] }[] = [];
  for (const [index, char] of node.characters.entries()) {
    const position = node.positions[index]!, style = styles[position];
    if (eqDisplaced(style)) {
      throw new EqUnsupported('EQ_TEXT_POSITION_UNSUPPORTED', 'Explicit run displacement is not inferred as a mathematical script.', position);
    }
    const script = eqScript(style);
    if (script !== 'baseline' && script !== 'superscript' && script !== 'subscript') {
      throw new EqUnsupported('EQ_TEXT_STYLE_UNSUPPORTED', 'Unknown instruction run script style.', position);
    }
    const previous = groups.at(-1);
    if (previous?.script === script) previous.characters.push(char);
    else groups.push({ script, characters: [char] });
  }
  for (const { script, characters } of groups) {
    const text = latexText(characters.join(''));
    if (script === 'baseline') result.push(text);
    else result.push((result.length ? '' : '{}') + (script === 'superscript' ? '^' : '_') + '{' + text + '}');
  }
}

export function renderEq(nodes: readonly EqNode[], styles: EqStyles): string {
  const render: Render = child => renderEq(child, styles);
  const result: string[] = [];
  for (const node of nodes) {
    if (node.kind === 'literal') renderLiteral(node, styles, result);
    else result.push(renderCommand(node, styles, render));
  }
  return result.join('');
}
