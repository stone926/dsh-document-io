import { plainAttr } from '../word/word-xml.js';
import { parseDrawingImageCrop } from '../office/office-image-crop.js';
import type { XmlNode } from '../word/word-xml.js';

export function relativeRectangle(rect: XmlNode | undefined, tiled = false) {
  if (rect) return parseDrawingImageCrop(['l', 't', 'r', 'b'].map(name => get(rect, name)), tiled);
}

export const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
export const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
export const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
export const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
export const P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
export const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram';

const STRICT = new Map([
  [A, 'http://purl.oclc.org/ooxml/drawingml/main'], [P, 'http://purl.oclc.org/ooxml/presentationml/main'],
  [R, 'http://purl.oclc.org/ooxml/officeDocument/relationships'], [M, 'http://purl.oclc.org/ooxml/officeDocument/math'],
  [C, 'http://purl.oclc.org/ooxml/drawingml/chart'], [DGM, 'http://purl.oclc.org/ooxml/drawingml/diagram'],
]);

export function isNamespace(actual: string | undefined, expected: string): boolean {
  return actual !== undefined && (actual === expected || actual === STRICT.get(expected));
}

export function isXml<T extends string>(node: XmlNode | undefined, ns: string, local: T): node is XmlNode & { readonly local: T } {
  return !!node && node.local === local && isNamespace(node.ns, ns);
}

export function child(node: XmlNode | undefined, ns: string, local: string): XmlNode | undefined {
  return node?.children.find(node => isXml(node, ns, local));
}

export function children(node: XmlNode | undefined, ns: string, local: string): XmlNode[] {
  return node?.children.filter(node => isXml(node, ns, local)) ?? [];
}

export function* descendants(node: XmlNode, ns?: string, local?: string): IterableIterator<XmlNode> {
  const strict = ns === undefined ? undefined : STRICT.get(ns);
  const levels: XmlNode[][] = [];
  const offsets: number[] = [];
  let depth = 0;
  let current: XmlNode | undefined = node;
  while (current) {
    if ((local === undefined || current.local === local) &&
      (ns === undefined || current.ns === ns || current.ns === strict)) yield current;
    const childNodes: XmlNode[] = current.children;
    if (childNodes.length) {
      levels[depth] = childNodes;
      offsets[depth++] = 1;
      current = childNodes[0];
      continue;
    }
    current = undefined;
    while (depth) {
      const level = depth - 1;
      const siblings = levels[level]!, offset = offsets[level]!;
      if (offset < siblings.length) {
        offsets[level] = offset + 1;
        current = siblings[offset];
        break;
      }
      depth--;
    }
  }
}

export function get(node: XmlNode | undefined, name: string): string | undefined {
  return node && plainAttr(node, name);
}

export function qattr(node: XmlNode | undefined, ns: string, local: string): string | undefined {
  if (!node) return undefined;
  for (let i = 0; i < node.attrs.length; i += 2) {
    const name = node.attrs[i]!, colon = name.indexOf(':');
    if (colon > 0 && name.slice(colon + 1) === local && isNamespace(node.scope.get(name.slice(0, colon)), ns)) return node.attrs[i + 1];
  }
  return undefined;
}

export function xmlInteger(value: string | undefined): number | undefined {
  if (value === undefined || !/^[+-]?\d+$/.test(value.trim())) return undefined;
  const number = Number(value);
  return Number.isSafeInteger(number) ? number : undefined;
}
