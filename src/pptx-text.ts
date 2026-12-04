import { A, P, child, children, descendants, get, isNamespace, isXml, xmlInteger } from './pptx-xml.js';
import { canonicalSymbolFont, decodeSymbol, isPuaCode } from './symbol-maps.js';
import { TITLE_TYPES, matchingPlaceholder, placeholderOf, placeholderType } from './pptx-placeholders.js';
import { levelOf } from './pptx-text-styles.js';
import type { DrawingTextStyles } from './pptx-text-styles.js';
import type { XmlNode } from './word-xml.js';

const DATE_FIELDS = /^(?:datetime|datetime(?:[1-9]|1[0-3]))$/;
const ROLES = new Map([
  ['sldNum', ['slide-number', 'SLIDE_NUMBER']], ['ftr', ['footer', 'FOOTER']],
  ['hdr', ['header', 'HEADER']], ['dt', ['date', 'DATE']],
]);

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
const formulaColumns = new WeakMap<XmlNode, string[]>();
const scriptMarkup = /<\/?(?:sub|sup)(?=[\s/>])[^<>]*>/gi;
export const SCRIPT_READING_TOKENS = /<\/?(?:sub|sup)>|&(?:amp|lt|gt);/g;

export function markParagraphFormula(run: XmlNode, columnRows?: string[]): void {
  paragraphFormulas.add(run);
  if (columnRows) formulaColumns.set(run, columnRows);
}

export function isParagraphFormula(run: XmlNode): boolean {
  return paragraphFormulas.has(run);
}

export function paragraphFormulaColumn(paragraph: XmlNode): string[] | undefined {
  const run = paragraph.children.find(child => formulaColumns.has(child));
  if (run && paragraph.children.every(child => child === run || !isXml(child, A, 'br') && !textNodes(child).trim())) {
    return formulaColumns.get(run);
  }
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
    if (isParagraphFormula(run)) { flush(); output.push(textNodes(run)); continue; }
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

type Marker = { kind: 'bullet'; label: string } | { kind: 'number' } | false;
interface BulletFonts { latin?: string; symbol?: string; charset?: string }

const WEBDINGS_BULLETS = new Map<number, string>([
  [0x33, '◂'], [0x34, '▸'], [0x35, '▴'], [0x36, '▾'],
  [0x3d, '•'], [0x61, '✓'], [0x67, '■'], [0x6e, '▪'], [0x72, '✕'],
]);
const DINGBAT_BULLET_FONT = /^(?:webdings|wingdings(?:\s*[23])?|marlett|monotype\s+sorts|zapf\s*dingbats)$/iu;

function decodeBulletChar(char: string | undefined, fonts: BulletFonts): string {
  if (!char) return '-';
  let out = '';
  for (const scalar of char) {
    const code = scalar.codePointAt(0)!;
    const font = isPuaCode(code) ? fonts.symbol : fonts.latin;
    const lowByte = code >= 0xf000 && code <= 0xf0ff ? code & 0xff : code;
    if (font && /^webdings$/iu.test(font.trim())) {
      const mapped = WEBDINGS_BULLETS.get(lowByte);
      if (mapped) {
        out += mapped;
        continue;
      }
      return '•';
    }
    const isSymbol = canonicalSymbolFont(font) !== undefined;
    if (isSymbol && (code >= 0x20 && code <= 0xff || code >= 0xf000 && code <= 0xf0ff)) {
      const [decoded] = decodeSymbol(font, code.toString(16).toUpperCase().padStart(4, '0'));
      if (decoded === undefined) return '-';
      out += decoded;
    } else if (isPuaCode(code) || code < 0x20) {
      return '-';
    } else if ((fonts.charset === '2' || (font !== undefined && DINGBAT_BULLET_FONT.test(font.trim())))
      && /[A-Za-z0-9]/u.test(scalar)) {
      return '•';
    } else {
      out += scalar;
    }
  }
  const trimmed = out.trim();
  return trimmed || '-';
}

function markerOf(properties: XmlNode, fonts: BulletFonts): Marker | undefined {
  if (child(properties, A, 'buNone')) return false;
  const buChar = child(properties, A, 'buChar');
  if (buChar) {
    return { kind: 'bullet', label: decodeBulletChar(get(buChar, 'char'), fonts) };
  }
  if (child(properties, A, 'buAutoNum')) return { kind: 'number' };
  if (child(properties, A, 'buBlip')) return { kind: 'bullet', label: '-' };
  return undefined;
}

function listMarker(styles: DrawingTextStyles, paragraph: XmlNode): Marker {
  const chain = styles.paragraphProperties(paragraph);
  let fonts: BulletFonts = {};
  for (const properties of chain) {
    const explicit = child(properties, A, 'buFont');
    if (explicit) {
      const typeface = styles.typeface(get(explicit, 'typeface'));
      fonts = { latin: typeface, symbol: typeface, charset: get(explicit, 'charset') };
      break;
    }
    if (child(properties, A, 'buFontTx')) {
      const run = paragraph.children.find(value => isXml(value, A, 'r') || isXml(value, A, 'fld'));
      const { latin, symbol } = styles.fonts(paragraph, child(run, A, 'rPr'), child(child(run, A, 'pPr'), A, 'defRPr'));
      fonts = { latin: latin?.typeface, symbol: (symbol ?? latin)?.typeface };
      break;
    }
  }
  for (const properties of chain) {
    const marker = markerOf(properties, fonts);
    if (marker !== undefined) return marker;
  }
  return levelOf(paragraph) > 0 ? { kind: 'bullet', label: '-' } : false;
}

export interface PptxParagraph {
  number: number;
  element: XmlNode;
  text: string;
  isList: boolean;
  marker?: string;
  depth?: number;
}

export function shapeParagraphs(shape: XmlNode, styles: DrawingTextStyles, slideNumber?: number): PptxParagraph[] {
  const result: PptxParagraph[] = [], openLists: { level: number; counter: bigint }[] = [];
  for (const [index, element] of children(child(shape, P, 'txBody'), A, 'p').entries()) {
    const text = paragraphText(element, '\n', slideNumber);
    if (!text.trim()) continue;
    const marker = listMarker(styles, element);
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

export function furnitureEvidence(shape: XmlNode, paragraph: XmlNode, styles: DrawingTextStyles): Record<string, unknown> | undefined {
  let placeholder = placeholderOf(shape), inherited = false;
  if (placeholder && get(placeholder, 'type') === undefined) {
    const layout = matchingPlaceholder(styles.layout?.root, placeholder, 'idx');
    if (layout) {
      placeholder = placeholderOf(layout);
      inherited = true;
    }
  }
  const role = ROLES.get(placeholderType(placeholder));
  if (role) return { kind: 'placeholder', role: role[0], placeholderType: role[1],
    ...(inherited && styles.layout ? { inheritedFrom: styles.layout.part } : {}) };
  const fields = children(paragraph, A, 'fld');
  if (!fields.length || paragraph.children.some(run => isNamespace(run.ns, A) && (run.local === 'r' || run.local === 'br') && textNodes(run).trim())) return undefined;
  const fieldTypes = fields.map(fieldType);
  if (fieldTypes.every(type => type === 'slidenum')) return { kind: 'field', role: 'slide-number', fieldTypes };
  if (fieldTypes.every(type => DATE_FIELDS.test(type))) return { kind: 'field', role: 'date', fieldTypes };
  return undefined;
}
