import { isNamespace } from './pptx-xml.js';
import { XmlNode } from '../word/word-xml.js';

const reparentedPaths = new WeakMap<XmlNode, number[]>();

export function sourceXmlPath(node: XmlNode): number[] {
  const suffix: number[] = [];
  for (let current: XmlNode | undefined = node; current; current = current.parent) {
    const prefix = reparentedPaths.get(current);
    if (prefix) return [...prefix, ...suffix.reverse()];
    if (current.parent) suffix.push(current.index);
  }
  return suffix.reverse();
}

export function appendNode(parent: XmlNode, ns: string, local: string, attributes: Record<string, string> = {}): XmlNode {
  const node = createNode(parent, ns, local, attributes, parent.children.length);
  if (parent.children.length) parent.children.push(node);
  else parent.children = [node];
  return node;
}

export function createNode(parent: XmlNode, ns: string, local: string, attributes: Record<string, string> = {}, index = 0): XmlNode {
  const binding = [...parent.scope].find(([, uri]) => isNamespace(uri, ns));
  const [prefix, uri] = binding ?? ['', ns];
  const scope = binding ? parent.scope : new Map([...parent.scope, ['', ns]]);
  const declared = binding ? [] : ['', ns];
  return new XmlNode(uri, local, prefix ? `${prefix}:${local}` : local, Object.entries(attributes).flat(), declared, scope, parent, index);
}

export function cloneNode(source: XmlNode, parent = source.parent,
  accept: (node: XmlNode) => boolean = () => true): XmlNode {
  const node = new XmlNode(source.ns, source.local, source.qname, source.attrs, source.declared, source.scope, parent, source.index);
  node.text = source.text;
  node.tail = source.tail;
  node.children = source.children.filter(accept).map(child => cloneNode(child, node, accept));
  return node;
}

export function replaceNode(original: XmlNode, replacements: readonly XmlNode[], keepTail = false): boolean {
  const parent = original.parent;
  if (!parent) return false;
  const at = parent.children.indexOf(original);
  if (at < 0) return false;
  for (const node of replacements) {
    if (node.parent && node.parent !== parent && !reparentedPaths.has(node)) reparentedPaths.set(node, sourceXmlPath(node));
    node.parent = parent;
  }
  if (keepTail && replacements.length === 1) replacements[0]!.tail = original.tail;
  if (!replacements.length) parent.children.splice(at, 1);
  else if (replacements.length === 1) parent.children[at] = replacements[0]!;
  else parent.children = [...parent.children.slice(0, at), ...replacements, ...parent.children.slice(at + 1)];
  original.parent = undefined;
  return true;
}

export function attached(node: XmlNode, root: XmlNode): boolean {
  for (let current: XmlNode | undefined = node; current; current = current.parent) if (current === root) return true;
  return false;
}

export function xmlText(node: XmlNode): string {
  let value = node.text;
  for (const child of node.children) value += xmlText(child) + child.tail;
  return value;
}
