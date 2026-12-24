import { missingMathSlot } from '../office/office-math-gaps.js';
import { OMML_MAX_DEPTH, OMML_NAMESPACES, OMML_PROPERTIES, OMML_SLOTS, OMML_WORD_PROPERTIES } from '../office/office-math-omml.js';
import { isSupportedWordFill, isWordOmmlMetadata, isWordRunTextFill } from '../office/office-math-omml-properties.js';
import { isPuaCode, UNKNOWN_SYMBOL } from '../font/symbol-maps.js';
import { WORD_NAMESPACES } from './word-package.js';
import { hasNonspace } from './word-text-space.js';
import { attr, attrLocal } from './word-xml.js';
import type { XmlNode } from './word-xml.js';

const TRANSPARENT_MATH = new Set(['oMath', 'oMathPara', 'r', 'e', 'num', 'den', 'sub', 'sup', 'deg', 'lim', 'fName', 'mr']);
const MATH_PROPERTIES = new Set(['mc', 'mathPr', ...OMML_PROPERTIES.keys()]);
for (const properties of OMML_PROPERTIES.values()) for (const property of properties) MATH_PROPERTIES.add(property);
const WORD_PROPERTIES = new Set(['vanish', ...OMML_WORD_PROPERTIES]);
const ENABLED = new Set(['1', 'true', 'on']);

function literal(text: string): string {
  let result = '';
  for (const character of text) {
    const code = character.codePointAt(0)!;
    if (isPuaCode(code)) result += UNKNOWN_SYMBOL;
    else if (code < 0x20 && !'\t\n\r'.includes(character)) {
      result += `[控制字符 U+${code.toString(16).toUpperCase().padStart(4, '0')}]`;
    } else result += character;
  }
  return result;
}

function mathChildren(node: XmlNode, name: string): XmlNode[] {
  return node.children.filter(child => child.local === name && OMML_NAMESPACES.has(child.ns));
}

function property(node: XmlNode, name: string, defaultValue = ''): string {
  for (const properties of node.children) {
    if (!properties.local.endsWith('Pr')) continue;
    const value = properties.children.find(child => child.local === name && OMML_NAMESPACES.has(child.ns));
    if (value) return attr(value, 'val') ?? '1';
  }
  return defaultValue;
}

function nestedText(root: XmlNode): string {
  const stack = [root], pieces: string[] = [];
  while (stack.length) {
    const node = stack.pop()!;
    if (node.local === 't') pieces.push(literal(node.text));
    for (let at = node.children.length - 1; at >= 0; at--) stack.push(node.children[at]!);
  }
  return pieces.join('');
}

export function recursiveWordOmmlText(root: XmlNode, display = false,
  resolveEmbeddedMath?: (node: XmlNode) => { latex: string } | undefined) {
  const limitations = new Set<string>();

  function unexpectedText(node: XmlNode, type: 'XML' | 'property' = 'XML', tail = false): string {
    const text = tail ? node.tail : node.text;
    if (!hasNonspace(text)) return '';
    limitations.add(`${node.local}: unexpected ${type}${tail ? ' tail' : ''} text`);
    if (display) return '[unplaced text] ' + literal(text);
    return `[OMML ${type} text: ${literal(text)}]`;
  }

  function missing(node: XmlNode, name: string): string {
    limitations.add(`${node.local}: missing ${name}`);
    if (display) return '[' + missingMathSlot(name) + ']';
    return `[OMML missing ${name}]`;
  }

  function render(node: XmlNode, depth: number): string {
    if (depth > OMML_MAX_DEPTH) {
      limitations.add('OMML nesting exceeds recursive text budget');
      if (display) return '[unknown layout] ' + nestedText(node);
      return `[OMML nesting limit: ${nestedText(node)}]`;
    }

    const tag = node.local;
    const isMath = OMML_NAMESPACES.has(node.ns);
    const content = (children: readonly XmlNode[]) => children.map(child => render(child, depth + 1)
      + (hasNonspace(child.tail) ? recordTail(node, child.tail) : '')).join('');
    const slot = (name: string, optional = false) => {
      const children = mathChildren(node, name);
      return children.length ? content(children) : optional ? '' : missing(node, name);
    };
    const joinedSlots = (name: string, separator: string) => {
      const children = mathChildren(node, name);
      return children.length ? children.map(child => content([child])).join(separator) : missing(node, name);
    };

    if (isMath) {
      if (tag === 't') return literal(node.text) + content(node.children);
      if (MATH_PROPERTIES.has(tag)) return unexpectedText(node, 'property') + content(node.children);
      if (TRANSPARENT_MATH.has(tag)) return unexpectedText(node) + content(node.children);

      const slots = OMML_SLOTS.get(tag);
      if (slots) {
        const extra = content(node.children.filter(child => !OMML_NAMESPACES.has(child.ns) || !slots.has(child.local)))
          + unexpectedText(node);
        let value: string;
        switch (tag) {
          case 'f': {
            const num = slot('num'), den = slot('den');
            value = /^noBar$/iu.test(property(node, 'type', 'bar')) ? `stack(${num}; ${den})` : `(${num})/(${den})`;
            break;
          }
          case 'sSub': case 'sSup': case 'sSubSup': case 'sPre': {
            const sub = slots.has('sub') ? `_{${slot('sub')}}` : '';
            const sup = slots.has('sup') ? `^{${slot('sup')}}` : '';
            const base = `(${slot('e')})`;
            value = tag === 'sPre' ? sub + sup + base : base + sub + sup;
            break;
          }
          case 'rad': {
            const degree = ENABLED.has(property(node, 'degHide')) ? '' : slot('deg', true);
            const base = slot('e');
            value = degree ? `root[${degree}](${base})` : `sqrt(${base})`;
            break;
          }
          case 'func': {
            const name = slot('fName'), argument = slot('e');
            value = name + (argument === '(' ? argument : `(${argument})`);
            break;
          }
          case 'limLow': case 'limUpp': value = `(${slot('e')})${tag === 'limLow' ? '_' : '^'}{${slot('lim')}}`; break;
          case 'nary': {
            const operator = literal(property(node, 'chr', '∫'));
            const sub = ENABLED.has(property(node, 'subHide')) ? '' : slot('sub', true);
            const sup = ENABLED.has(property(node, 'supHide')) ? '' : slot('sup', true);
            value = operator + (sub ? `_{${sub}}` : '') + (sup ? `^{${sup}}` : '') + `(${slot('e')})`;
            break;
          }
          case 'd': {
            const inner = joinedSlots('e', literal(property(node, 'sepChr', '|')));
            value = literal(property(node, 'begChr', '(')) + inner + literal(property(node, 'endChr', ')'));
            break;
          }
          case 'm': {
            const rows = mathChildren(node, 'mr').map(row => {
              const cells = mathChildren(row, 'e');
              const inner = cells.length ? cells.map(cell => content([cell])).join(', ') : missing(row, 'e');
              return unexpectedText(row) + inner
                + content(row.children.filter(child => !OMML_NAMESPACES.has(child.ns) || child.local !== 'e'))
                + unexpectedText(row, 'XML', true);
            });
            value = `matrix[${rows.length ? rows.join('; ') : missing(node, 'mr')}]`;
            break;
          }
          case 'eqArr': value = `array[${joinedSlots('e', '; ')}]`; break;
          default: {
            const character = property(node, 'chr');
            value = tag + (character ? `[${literal(character)}]` : '') + `(${slot('e')})`;
          }
        }
        return value + extra;
      }
    } else if (isWordOmmlMetadata(node)) return '';
    else if (WORD_NAMESPACES.has(node.ns) && WORD_PROPERTIES.has(tag)) return content(node.children);
    else if (isWordRunTextFill(node) && isSupportedWordFill(node)) return '';
    else if (WORD_NAMESPACES.has(node.ns) && tag === 'object' && resolveEmbeddedMath) {
      const embedded = resolveEmbeddedMath(node);
      if (embedded) return embedded.latex;
    }

    const label = isMath ? tag : `{${node.ns}}${tag}`;
    limitations.add(`uninterpreted structure ${label}`);
    if (display) return '[unreadable part]' + literal(node.text) + content(node.children);
    const attributes: string[] = [];
    for (let at = 0; at < node.attrs.length; at += 2) {
      attributes.push(` ${attrLocal(node.attrs[at]!)}=${literal(node.attrs[at + 1]!)}`);
    }
    return `[OMML ${label}${attributes.join('')}: ${literal(node.text)}${content(node.children)}]`;
  }

  function recordTail(parent: XmlNode, text: string): string {
    limitations.add(`${parent.local}: unexpected XML tail text`);
    if (display) return '[unplaced text] ' + literal(text);
    return `[OMML XML text: ${literal(text)}]`;
  }

  let text = render(root, 0);
  if (!hasNonspace(text)) {
    text = display ? '[empty formula]' : '[OMML empty equation]';
    limitations.add('Source equation has no visible content');
  }
  const sorted = [...limitations].sort();
  return { text, limitations: sorted, provenance: { backend: 'omml-recursive-text',
    scope: 'single source OMML; linear structural approximation', limitations: sorted, typographyAndPlacement: 'not-reconstructed' } };
}
