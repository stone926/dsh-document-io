import { A, P, child, children, descendants, get, isNamespace, isXml, xmlInteger } from './pptx-xml.js';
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

export function paragraphText(paragraph: XmlNode, lineBreak = ' '): string {
  let text = '';
  for (const run of paragraph.children) {
    if (!isNamespace(run.ns, A)) continue;
    if (run.local === 'br') text += lineBreak;
    else if (run.local === 'r' || run.local === 'fld') text += textNodes(run);
  }
  return text;
}

export function joinedParagraphs(body: XmlNode | undefined): string {
  return children(body, A, 'p').map(paragraph => paragraphText(paragraph).trim()).filter(Boolean).join('\n');
}

function levelOf(paragraph: XmlNode): number {
  return Math.max(0, Math.min(8, xmlInteger(get(child(paragraph, A, 'pPr'), 'lvl')) ?? 0));
}

type Marker = 'bullet' | 'number' | false;

function markerOf(properties: XmlNode | undefined): Marker | undefined {
  if (child(properties, A, 'buNone')) return false;
  if (child(properties, A, 'buChar')) return 'bullet';
  if (child(properties, A, 'buAutoNum')) return 'number';
  if (child(properties, A, 'buBlip')) return 'bullet';
  return undefined;
}

function listStyle(shape: XmlNode | undefined): XmlNode | undefined {
  return child(child(shape, P, 'txBody'), A, 'lstStyle');
}

export class ListStyles {
  constructor(readonly slide: XmlNode, readonly layout?: XmlNode, readonly master?: XmlNode, readonly layoutPart?: string) {}

  marker(shape: XmlNode, paragraph: XmlNode): Marker {
    const level = levelOf(paragraph), key = `lvl${level + 1}pPr`;
    const direct = markerOf(child(paragraph, A, 'pPr')) ?? markerOf(child(listStyle(shape), A, key));
    if (direct !== undefined) return direct;
    const placeholder = placeholderOf(shape);
    const layout = placeholder && matchingPlaceholder(this.layout, placeholder, 'idx');
    if (placeholder && layout) {
      const kind = placeholderType(placeholder), master = matchingPlaceholder(this.master, placeholder, 'type');
      const name = kind === 'body' || kind === 'obj' ? 'bodyStyle' : TITLE_TYPES.has(kind) ? 'titleStyle' : 'otherStyle';
      const style = child(child(this.master, P, 'txStyles'), P, name);
      return markerOf(child(listStyle(layout), A, key)) ?? markerOf(child(listStyle(master), A, key))
        ?? markerOf(child(style, A, key)) ?? (level > 0 && 'bullet');
    }
    return level > 0 && 'bullet';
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

export function shapeParagraphs(shape: XmlNode, styles: ListStyles): PptxParagraph[] {
  const result: PptxParagraph[] = [], openLists: { level: number; counter: bigint }[] = [];
  for (const [index, element] of children(child(shape, P, 'txBody'), A, 'p').entries()) {
    const text = paragraphText(element, '\n');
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
    if (marker === 'number') {
      if (!current.counter) {
        const value = get(child(child(element, A, 'pPr'), A, 'buAutoNum'), 'startAt')?.trim() ?? '';
        const start = /^[+-]?\d{1,18}$/.test(value) ? BigInt(value) : 1n;
        current.counter = start > 0n ? start - 1n : 0n;
      }
      label = `${++current.counter}.`;
    } else current.counter = 0n;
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
  const fieldTypes = fields.map(field => (get(field, 'type') ?? '').toLowerCase());
  if (fieldTypes.every(type => type === 'slidenum')) return { kind: 'field', role: 'slide-number', fieldTypes };
  if (fieldTypes.every(type => DATE_FIELDS.test(type))) return { kind: 'field', role: 'date', fieldTypes };
  return undefined;
}
