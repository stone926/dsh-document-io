import { P, child, get, isNamespace, isXml, xmlInteger } from './pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

export const SHAPE_TAGS = new Set(['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp', 'contentPart']);
export const TITLE_TYPES = new Set(['title', 'ctrTitle']);
const NONVISUAL_TAGS = new Set(['nvSpPr', 'nvPicPr', 'nvGraphicFramePr', 'nvGrpSpPr', 'nvCxnSpPr']);
const MASTER_TYPES = new Map([
  ...['body', 'chart', 'clipArt', 'dgm', 'media', 'obj', 'pic', 'subTitle', 'tbl'].map(type => [type, 'body'] as const),
  ['ctrTitle', 'title'], ['title', 'title'], ['dt', 'dt'], ['ftr', 'ftr'], ['hdr', 'hdr'], ['sldNum', 'sldNum'],
]);
const indexes = new WeakMap<XmlNode, {
  types: Map<string, XmlNode | null>; indices: Map<number, XmlNode | null>;
}>();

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

function placeholderIndex(placeholder: XmlNode): number | undefined {
  const index = xmlInteger(get(placeholder, 'idx') ?? '0');
  return index !== undefined && index >= 0 && index < 0xffffffff ? index : undefined;
}

function indexShapes(root: XmlNode) {
  const types = new Map<string, XmlNode | null>(), indices = new Map<number, XmlNode | null>();
  for (const shape of shapeTreeElement(root)?.children ?? []) {
    const placeholder = placeholderOf(shape);
    if (!placeholder) continue;
    const type = placeholderType(placeholder), index = placeholderIndex(placeholder);
    types.set(type, types.has(type) ? null : shape);
    if (index !== undefined) indices.set(index, indices.has(index) ? null : shape);
  }
  const indexed = { types, indices };
  indexes.set(root, indexed);
  return indexed;
}

export function matchingPlaceholder(root: XmlNode | undefined, source: XmlNode, by: 'type' | 'idx', type?: string): XmlNode | undefined {
  if (!root) return;
  const { types, indices } = indexes.get(root) ?? indexShapes(root);
  if (by === 'type') return types.get(type ?? placeholderType(source)) ?? undefined;
  const index = placeholderIndex(source);
  return index === undefined ? undefined : indices.get(index) ?? undefined;
}

export function masterPlaceholder(master: XmlNode | undefined, layoutPlaceholder: XmlNode): XmlNode | undefined {
  const type = MASTER_TYPES.get(placeholderType(layoutPlaceholder));
  return type ? matchingPlaceholder(master, layoutPlaceholder, 'type', type) : undefined;
}

export function masterTextStyle(placeholder: XmlNode | undefined): string {
  if (!placeholder) return 'otherStyle';
  const type = placeholderType(placeholder);
  if (TITLE_TYPES.has(type)) return 'titleStyle';
  return MASTER_TYPES.get(type) === 'body' ? 'bodyStyle' : 'otherStyle';
}
