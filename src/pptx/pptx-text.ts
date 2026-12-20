import { scriptText } from '../office/office-scripts.js';
import type { TextHighlight } from '../office/office-highlights.js';
import { rowAccents, uniformRgb } from '../office/office-row-colors.js';
import { A, P, R, child, children, descendants, get, isNamespace, isXml, qattr, xmlInteger } from './pptx-xml.js';
import { canonicalSymbolFont, isPuaCode, symbolMarker, type SymbolEvidence } from '../font/symbol-maps.js';
import { TITLE_TYPES, matchingPlaceholder, placeholderOf, placeholderType } from './pptx-placeholders.js';
import type { DrawingFontFace } from './pptx-fonts.js';
import { levelOf } from './pptx-text-styles.js';
import type { DrawingTextStyles } from './pptx-text-styles.js';
import type { XmlNode } from '../word/word-xml.js';
import { alignParagraphs, alignedRun } from './pptx-aligned-columns.js';
import { delimitedFormula } from '../office/formula-reading.js';
import { FURNITURE_ROLES } from './pptx-furniture.js';

const DATE_FIELDS = /^(?:datetime|datetime(?:[1-9]|1[0-3]))$/;

const readingText = new WeakMap<XmlNode, string>();

export function setDrawingTextReading(node: XmlNode, text: string): void {
  readingText.set(node, text);
}

export function drawingTextReading(node: XmlNode): string {
  return readingText.get(node) ?? node.text;
}

function textNodes(node: XmlNode): string {
  let text = '';
  for (const value of descendants(node, A, 't')) text += drawingTextReading(value);
  return text;
}

function fieldType(field: XmlNode): string {
  return (get(field, 'type') ?? '').toLowerCase();
}

type ScriptTag = 'sub' | 'sup';
const paragraphFormulas = new WeakSet<XmlNode>();
const formulaColumns = new WeakMap<XmlNode, string[]>();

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

export type HyperlinkResolver = (hlink: XmlNode) => string | undefined;

export function paragraphText(
  paragraph: XmlNode,
  lineBreak = ' ',
  slideNumber?: number,
  resolveHyperlink?: HyperlinkResolver,
  aligned = false,
): string {
  const defaults = get(child(child(paragraph, A, 'pPr'), A, 'defRPr'), 'baseline');
  const output: string[] = [], pending: string[] = [];
  let tag: ScriptTag | undefined;
  let activeLinkKey: string | undefined;
  let activeLinkLabel: string | undefined;
  const flush = () => {
    if (!pending.length) return;
    const text = pending.join('');
    output.push(scriptText(text, tag));
    pending.length = 0;
    tag = undefined;
  };
  const flushLink = () => {
    if (!activeLinkLabel) return;
    flush();
    output.push(` ${activeLinkLabel}`);
    activeLinkKey = undefined;
    activeLinkLabel = undefined;
  };
  const append = (text: string, nextTag?: ScriptTag) => {
    if (tag !== nextTag) flush();
    tag = nextTag;
    if (text) pending.push(text);
  };

  for (const run of paragraph.children) {
    if (isXml(run, A, 'br')) { flushLink(); append(lineBreak); continue; }
    if (isParagraphFormula(run)) { flushLink(); flush(); output.push((aligned ? alignedRun(run) : undefined) ?? delimitedFormula(textNodes(run))); continue; }
    const field = isXml(run, A, 'fld');
    if (!field && !isXml(run, A, 'r')) { flushLink(); if (tag) flush(); continue; }
    const rPr = child(run, A, 'rPr');
    const hlink = resolveHyperlink ? child(rPr, A, 'hlinkClick') : undefined;
    const linkKey = hlink ? `${qattr(hlink, R, 'id') ?? ''}\0${get(hlink, 'action') ?? ''}` : undefined;
    if (linkKey !== activeLinkKey) {
      flushLink();
      if (hlink && resolveHyperlink) {
        const label = resolveHyperlink(hlink);
        if (label) {
          activeLinkKey = linkKey;
          activeLinkLabel = label;
        }
      }
    }
    const text = field && slideNumber !== undefined && fieldType(run) === 'slidenum' ? String(slideNumber) : textNodes(run);
    const script = scriptTag(get(rPr, 'baseline') ?? defaults);
    if (field && tag) flush();
    if (!script) { if (text) append(text); continue; }

    for (const line of text.split(/(\r\n?|\n)/)) {
      if (line) append(line, /^[\r\n]/.test(line) ? undefined : script);
    }
    if (field && tag) flush();
  }
  flushLink();
  flush();
  return output.join('');
}

export function extractShapeHyperlink(shape: XmlNode, resolveHyperlink: HyperlinkResolver): string | undefined {
  const nonvisual = child(shape, P, 'nvSpPr') ?? child(shape, P, 'nvPicPr') ?? child(shape, P, 'nvGraphicFramePr');
  const cNvPr = child(nonvisual, P, 'cNvPr');
  const hlink = child(cNvPr, A, 'hlinkClick');
  return hlink ? resolveHyperlink(hlink) : undefined;
}

export function joinedParagraphs(body: XmlNode | undefined, slideNumber?: number): string {
  return cellParagraphs(body, slideNumber).text;
}

type Marker = { kind: 'bullet'; label: string; symbols?: SymbolEvidence[] } | { kind: 'number' } | false;
interface BulletFonts { latin?: string; symbol?: string; charset?: string; face?: DrawingFontFace }

function decodeBulletChar(char: string | undefined, fonts: BulletFonts, styles: DrawingTextStyles): Marker {
  if (!char) return { kind: 'bullet', label: '-' };
  let out = '', missing = false, scalarIndex = 0;
  const symbols: SymbolEvidence[] = [];
  for (const scalar of char) {
    const index = scalarIndex++, code = scalar.codePointAt(0)!, pua = isPuaCode(code);
    const font = pua ? fonts.symbol ?? fonts.latin : fonts.latin;
    const symbolEncoding = Boolean(canonicalSymbolFont(font) || fonts.charset === '2');
    if (!pua && code >= 0x20 && !(code <= 0xff && symbolEncoding)) {
      out += scalar;
      continue;
    }
    const marker = symbolMarker(code), sourceCodepoint = marker.slice(1, -1);
    const [decoded, evidence] = styles.decodeFont(font, fonts.face, sourceCodepoint.slice(2));
    symbols.push({ ...evidence, scalarIndex: index, sourceCodepoint, sourceBullet: char, sourceKind: 'drawingml-bullet',
      ...(decoded === undefined ? { marker } : { decoded }) });
    missing ||= decoded === undefined;
    out += decoded ?? '';
  }
  return { kind: 'bullet', label: missing ? '-' : out.trim() || '-', ...(symbols.length && { symbols }) };
}

function markerOf(properties: XmlNode, fonts: BulletFonts, styles: DrawingTextStyles): Marker | undefined {
  if (child(properties, A, 'buNone')) return false;
  const buChar = child(properties, A, 'buChar');
  if (buChar) return decodeBulletChar(get(buChar, 'char'), fonts, styles);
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
      fonts = { latin: typeface, symbol: typeface, charset: get(explicit, 'charset'), face: 'regular' };
      break;
    }
    if (child(properties, A, 'buFontTx')) {
      const run = paragraph.children.find(value => isXml(value, A, 'r') || isXml(value, A, 'fld'));
      const { latin, symbol, face } = styles.fonts(paragraph, child(run, A, 'rPr'), child(child(run, A, 'pPr'), A, 'defRPr'));
      fonts = { latin: latin?.typeface, symbol: (symbol ?? latin)?.typeface, face };
      break;
    }
  }
  for (const properties of chain) {
    const marker = markerOf(properties, fonts, styles);
    if (marker !== undefined) return marker;
  }
  return levelOf(paragraph) > 0 ? { kind: 'bullet', label: '-' } : false;
}

export interface PptxParagraph {
  accent?: string;
  highlights?: TextHighlight[];
  alignedColumns?: import('../grid-types.js').AlignedColumns;
  number: number;
  element: XmlNode;
  text: string;
  isList: boolean;
  marker?: string;
  depth?: number;
  bulletSymbols?: SymbolEvidence[];
}

function directRgb(fill: XmlNode | undefined) {
  const color = child(fill, A, 'srgbClr'), rgb = get(color, 'val');
  if (rgb && /^[\da-f]{6}$/iu.test(rgb) && fill!.children.length === 1 && !color!.children.length) return '#' + rgb.toUpperCase();
}

// Apply a source highlight only to the corresponding characters. A
// substituted field, equation or inserted link can change that offset.
function paragraphHighlights(paragraph: XmlNode, text: string) {
  if (!paragraph.children.some(r => child(child(r, A, 'rPr'), A, 'highlight'))) return;
  const marks: TextHighlight[] = [];
  let at = 0;
  for (const run of paragraph.children) {
    if (isXml(run, A, 'pPr') || isXml(run, A, 'endParaRPr')) continue;
    if (isXml(run, A, 'br') && /[ \n]/u.test(text[at] ?? '')) { at++; continue; }
    if (isParagraphFormula(run) || !isXml(run, A, 'r') && !isXml(run, A, 'fld')) return;
    const value = textNodes(run);
    if (!text.startsWith(value, at)) return;
    const rgb = directRgb(child(child(run, A, 'rPr'), A, 'highlight'));
    if (rgb && !/^#([A-F\d]{2})\1\1$/u.test(rgb) && value.trim()) {
      const start = at + value.length - value.trimStart().length, end = at + value.trimEnd().length;
      const prior = marks.at(-1);
      if (prior?.rgb === rgb && /^ *$/u.test(text.slice(prior.end, start))) prior.end = end;
      else marks.push({ start, end, rgb });
    }
    at += value.length;
  }
  if (marks.length && at === text.length) return marks;
}

export function cellParagraphs(body: XmlNode | undefined, slideNumber?: number) {
  const marks: TextHighlight[] = [];
  let text = '';
  for (const element of children(body, A, 'p')) {
    const raw = paragraphText(element, ' ', slideNumber), value = raw.trim();
    if (!value) continue;
    if (text) text += '\n';
    const base = text.length - (raw.length - raw.trimStart().length);
    for (const m of paragraphHighlights(element, raw) ?? []) marks.push({ ...m, start: m.start + base, end: m.end + base });
    text += value;
  }
  return { text, ...(marks.length && { highlights: marks }) };
}

function paragraphColor(paragraph: XmlNode) {
  const colors: string[] = [];
  for (const run of paragraph.children) {
    if (isXml(run, A, 'pPr') || isXml(run, A, 'endParaRPr')) continue;
    if (!isXml(run, A, 'r') && !isXml(run, A, 'fld')) return;
    if (!textNodes(run).trim()) continue;
    const props = child(run, A, 'rPr'), fill = child(props, A, 'solidFill');
    const rgb = directRgb(fill);
    if (!rgb || child(props, A, 'noFill')) return;
    colors.push(rgb);
  }
  return uniformRgb(colors);
}

export function shapeParagraphs(
  shape: XmlNode,
  styles: DrawingTextStyles,
  slideNumber?: number,
  resolveHyperlink?: HyperlinkResolver,
): PptxParagraph[] {
  const result: PptxParagraph[] = [], openLists: { level: number; counter: bigint }[] = [];
  for (const [index, element] of children(child(shape, P, 'txBody'), A, 'p').entries()) {
    const text = paragraphText(element, '\n', slideNumber, resolveHyperlink);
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
    const bulletSymbols = marker.kind === 'bullet' ? marker.symbols : undefined;
    result.push({ ...record, marker: label, depth: openLists.length, ...(bulletSymbols && { bulletSymbols }) });
  }
  alignParagraphs(result, element => paragraphText(element, '\n', slideNumber, resolveHyperlink, true));
  for (const row of result) {
    const marks = !row.alignedColumns && paragraphHighlights(row.element, row.text);
    if (marks) row.highlights = marks;
  }
  if (result.length > 1) {
    const colors = rowAccents(result.map(row => !row.alignedColumns ? paragraphColor(row.element) : undefined), result.map(row => row.depth));
    colors.forEach((color, i) => { if (color) result[i]!.accent = color; });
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
  const role = FURNITURE_ROLES.get(placeholderType(placeholder));
  if (role) return { kind: 'placeholder', role: role[0], placeholderType: role[1],
    ...(inherited && styles.layout ? { inheritedFrom: styles.layout.part } : {}) };
  const fields = children(paragraph, A, 'fld');
  if (!fields.length || paragraph.children.some(run => isNamespace(run.ns, A) && (run.local === 'r' || run.local === 'br') && textNodes(run).trim())) return undefined;
  const fieldTypes = fields.map(fieldType);
  if (fieldTypes.every(type => type === 'slidenum')) return { kind: 'field', role: 'slide-number', fieldTypes };
  if (fieldTypes.every(type => DATE_FIELDS.test(type))) return { kind: 'field', role: 'date', fieldTypes };
  return undefined;
}
