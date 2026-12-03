import { A, P, child, children, descendants, get, isNamespace, isXml, xmlInteger } from './pptx-xml.js';
import { canonicalSymbolFont, decodeSymbol, isPuaCode } from './symbol-maps.js';
import type { XmlNode } from './word-xml.js';

export const SHAPE_TAGS = new Set(['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp', 'contentPart']);
const NONVISUAL_TAGS = new Set(['nvSpPr', 'nvPicPr', 'nvGraphicFramePr', 'nvGrpSpPr', 'nvCxnSpPr']);
const TITLE_TYPES = new Set(['title', 'ctrTitle']);
const DATE_FIELDS = /^(?:datetime|datetime(?:[1-9]|1[0-3]))$/;
const ROLES = new Map([
  ['sldNum', ['slide-number', 'SLIDE_NUMBER']], ['ftr', ['footer', 'FOOTER']],
  ['hdr', ['header', 'HEADER']], ['dt', ['date', 'DATE']],
]);

export function shapeNonvisual(shape: XmlNode): XmlNode | undefined {
  return shape.children.find(node => isNamespace(node.ns, P) && NONVISUAL_TAGS.has(node.local));
}

export function placeholderOf(shape: XmlNode): XmlNode | undefined {
  return child(child(shapeNonvisual(shape), P, 'nvPr'), P, 'ph');
}

export function shapeTreeElement(root: XmlNode | undefined): XmlNode | undefined {
  if (isXml(root, P, 'spTree')) return root;
  return child(child(root, P, 'cSld'), P, 'spTree');
}

export function placeholderType(placeholder: XmlNode | undefined): string {
  return get(placeholder, 'type') ?? 'obj';
}

export function matchingPlaceholder(root: XmlNode | undefined, source: XmlNode, by: 'type' | 'idx', type?: string): XmlNode | undefined {
  const value = by === 'type' ? type ?? placeholderType(source) : xmlInteger(get(source, 'idx') ?? '0');
  if (value === undefined) return undefined;
  return shapeTreeElement(root)?.children.find(shape => {
    const placeholder = placeholderOf(shape);
    return placeholder !== undefined && (by === 'type' ? placeholderType(placeholder) : xmlInteger(get(placeholder, 'idx') ?? '0')) === value;
  });
}

function textNodes(node: XmlNode): string {
  let text = '';
  for (const value of descendants(node, A, 't')) text += value.text;
  return text;
}

function fieldType(field: XmlNode): string {
  return (get(field, 'type') ?? '').toLowerCase();
}

type ScriptTag = 'sub' | 'sup';
const paragraphFormulas = new WeakSet<XmlNode>();
const scriptMarkup = /<\/?(?:sub|sup)(?=[\s/>])[^<>]*>/gi;
export const SCRIPT_READING_TOKENS = /<\/?(?:sub|sup)>|&(?:amp|lt|gt);/g;

export function markParagraphFormula(run: XmlNode): void {
  paragraphFormulas.add(run);
}

function scriptTag(value: string | undefined): ScriptTag | undefined {
  const lexical = value?.trim() ?? '';
  const baseline = /^[+-]?(?:\d+(?:\.\d+)?|\.\d+)%$/.test(lexical)
    ? Number(lexical.slice(0, -1)) : xmlInteger(lexical) ?? 0;
  if (Number.isFinite(baseline) && baseline !== 0) return baseline < 0 ? 'sub' : 'sup';
}

function escapeScriptText(value: string): string {
  return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
}

export function paragraphText(paragraph: XmlNode, lineBreak = ' ', slideNumber?: number): string {
  const defaults = get(child(child(paragraph, A, 'pPr'), A, 'defRPr'), 'baseline');
  const output: string[] = [], pending: string[] = [];
  let tag: ScriptTag | undefined;
  const flush = () => {
    if (!pending.length) return;
    const text = pending.join('');
    output.push(tag ? `<${tag}>${escapeScriptText(text)}</${tag}>` : text.replace(scriptMarkup, escapeScriptText));
    pending.length = 0;
    tag = undefined;
  };
  const append = (text: string, nextTag?: ScriptTag) => {
    if (tag !== nextTag) flush();
    tag = nextTag;
    if (text) pending.push(text);
  };

  for (const run of paragraph.children) {
    if (isXml(run, A, 'br')) { append(lineBreak); continue; }
    if (paragraphFormulas.has(run)) { flush(); output.push(textNodes(run)); continue; }
    const field = isXml(run, A, 'fld');
    if (!field && !isXml(run, A, 'r')) { if (tag) flush(); continue; }
    const text = field && slideNumber !== undefined && fieldType(run) === 'slidenum' ? String(slideNumber) : textNodes(run);
    const script = scriptTag(get(child(run, A, 'rPr'), 'baseline') ?? defaults);
    if (field && tag) flush();
    if (!script) { if (text) append(text); continue; }

    for (const line of text.split(/(\r\n?|\n)/)) {
      if (line) append(line, /^[\r\n]/.test(line) ? undefined : script);
    }
    if (field && tag) flush();
  }
  flush();
  return output.join('');
}

export function joinedParagraphs(body: XmlNode | undefined, slideNumber?: number): string {
  return children(body, A, 'p').map(paragraph => paragraphText(paragraph, ' ', slideNumber).trim()).filter(Boolean).join('\n');
}

function levelOf(paragraph: XmlNode): number {
  return Math.max(0, Math.min(8, xmlInteger(get(child(paragraph, A, 'pPr'), 'lvl')) ?? 0));
}

type Marker = { kind: 'bullet'; label: string } | { kind: 'number' } | false;

function decodeBulletChar(char: string | undefined, font: string | undefined): string {
  if (!char) return '-';
  const isSymbol = canonicalSymbolFont(font) !== undefined;
  let out = '';
  for (const scalar of char) {
    const code = scalar.codePointAt(0)!;
    if (isSymbol && (code >= 0x20 && code <= 0xff || code >= 0xf000 && code <= 0xf0ff)) {
      const [decoded] = decodeSymbol(font, code.toString(16).toUpperCase().padStart(4, '0'));
      if (decoded === undefined) return '-';
      out += decoded;
    } else if (isPuaCode(code) || code < 0x20) {
      return '-';
    } else {
      out += scalar;
    }
  }
  const trimmed = out.trim();
  return trimmed || '-';
}

function markerOf(properties: XmlNode | undefined, fallbackFont?: string): Marker | undefined {
  if (child(properties, A, 'buNone')) return false;
  const buChar = child(properties, A, 'buChar');
  if (buChar) {
    const font = get(child(properties, A, 'buFont'), 'typeface') ?? fallbackFont;
    return { kind: 'bullet', label: decodeBulletChar(get(buChar, 'char'), font) };
  }
  if (child(properties, A, 'buAutoNum')) return { kind: 'number' };
  if (child(properties, A, 'buBlip')) return { kind: 'bullet', label: '-' };
  return undefined;
}

function bulletFontOf(properties: XmlNode | undefined): string | undefined {
  return get(child(properties, A, 'buFont'), 'typeface');
}

function listStyle(shape: XmlNode | undefined): XmlNode | undefined {
  return child(child(shape, P, 'txBody'), A, 'lstStyle');
}

export class ListStyles {
  constructor(readonly slide: XmlNode, readonly layout?: XmlNode, readonly master?: XmlNode, readonly layoutPart?: string) {}

  marker(shape: XmlNode, paragraph: XmlNode): Marker {
    const level = levelOf(paragraph), key = `lvl${level + 1}pPr`;
    const pPr = child(paragraph, A, 'pPr');
    const shapeLvl = child(listStyle(shape), A, key);
    const placeholder = placeholderOf(shape);
    const layout = placeholder && matchingPlaceholder(this.layout, placeholder, 'idx');
    const chain: (XmlNode | undefined)[] = [pPr, shapeLvl];
    if (placeholder && layout) {
      const kind = placeholderType(placeholder), master = matchingPlaceholder(this.master, placeholder, 'type');
      const name = kind === 'body' || kind === 'obj' ? 'bodyStyle' : TITLE_TYPES.has(kind) ? 'titleStyle' : 'otherStyle';
      const style = child(child(this.master, P, 'txStyles'), P, name);
      chain.push(child(listStyle(layout), A, key), child(listStyle(master), A, key), child(style, A, key));
    }
    let inheritedFont: string | undefined;
    for (let index = chain.length - 1; index >= 0; index--) {
      const font = bulletFontOf(chain[index]);
      if (font) inheritedFont = font;
    }
    for (let index = 0; index < chain.length; index++) {
      let nextFont = inheritedFont;
      for (let after = index + 1; after < chain.length; after++) {
        const font = bulletFontOf(chain[after]);
        if (font) { nextFont = font; break; }
      }
      const found = markerOf(chain[index], nextFont);
      if (found !== undefined) return found;
    }
    return level > 0 ? { kind: 'bullet', label: '-' } : false;
  }
}

export interface PptxParagraph {
  number: number;
  element: XmlNode;
  text: string;
  isList: boolean;
  marker?: string;
  depth?: number;
}

export function shapeParagraphs(shape: XmlNode, styles: ListStyles, slideNumber?: number): PptxParagraph[] {
  const result: PptxParagraph[] = [], openLists: { level: number; counter: bigint }[] = [];
  for (const [index, element] of children(child(shape, P, 'txBody'), A, 'p').entries()) {
    const text = paragraphText(element, '\n', slideNumber);
    if (!text.trim()) continue;
    const marker = styles.marker(shape, element);
    const record = { number: index + 1, element, text, isList: Boolean(marker) };
    if (!marker) {
      openLists.length = 0;
      result.push(record);
      continue;
    }
    const level = levelOf(element);
    while (openLists.length && openLists.at(-1)!.level > level) openLists.pop();
    if (!openLists.length || openLists.at(-1)!.level < level) openLists.push({ level, counter: 0n });
    const current = openLists.at(-1)!;
    let label = '-';
    if (marker.kind === 'number') {
      if (!current.counter) {
        const value = get(child(child(element, A, 'pPr'), A, 'buAutoNum'), 'startAt')?.trim() ?? '';
        const start = /^[+-]?\d{1,18}$/.test(value) ? BigInt(value) : 1n;
        current.counter = start > 0n ? start - 1n : 0n;
      }
      label = `${++current.counter}.`;
    } else {
      current.counter = 0n;
      label = marker.label;
    }
    result.push({ ...record, marker: label, depth: openLists.length });
  }
  return result;
}

export function isTitle(shape: XmlNode): boolean {
  return TITLE_TYPES.has(placeholderType(placeholderOf(shape)));
}

export function furnitureEvidence(shape: XmlNode, paragraph: XmlNode, styles: ListStyles): Record<string, unknown> | undefined {
  let placeholder = placeholderOf(shape), inherited = false;
  if (placeholder && get(placeholder, 'type') === undefined) {
    const layout = matchingPlaceholder(styles.layout, placeholder, 'idx');
    if (layout) {
      placeholder = placeholderOf(layout);
      inherited = true;
    }
  }
  const role = ROLES.get(placeholderType(placeholder));
  if (role) return { kind: 'placeholder', role: role[0], placeholderType: role[1],
    ...(inherited && styles.layoutPart ? { inheritedFrom: styles.layoutPart } : {}) };
  const fields = children(paragraph, A, 'fld');
  if (!fields.length || paragraph.children.some(run => isNamespace(run.ns, A) && (run.local === 'r' || run.local === 'br') && textNodes(run).trim())) return undefined;
  const fieldTypes = fields.map(fieldType);
  if (fieldTypes.every(type => type === 'slidenum')) return { kind: 'field', role: 'slide-number', fieldTypes };
  if (fieldTypes.every(type => DATE_FIELDS.test(type))) return { kind: 'field', role: 'date', fieldTypes };
  return undefined;
}
