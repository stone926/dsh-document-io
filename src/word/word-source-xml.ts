import { sizeBudgetError } from '../errors.js';
import type { WordPackage } from './word-package.js';
import { serializeXmlFragment, serializeXmlRange, stopXml } from './word-xml.js';
import type { XmlNode, XmlVisit } from './word-xml.js';
import type { WordXmlTarget } from './word-reader-types.js';

const BINDING_NAMESPACE = 'urn:dsh:docio:source-binding';

export function hasSourceXml(object: WordXmlTarget): boolean {
  return typeof object.attributes.sourceXmlKind === 'string';
}

interface Target<T> {
  owner: T;
  kind: 'fragment' | 'span' | 'boundaries';
  start: number[]; finish: number[];
  root: number[];
}

interface Trie {
  children: Map<number, Trie>;
  keep: boolean;
  ranges: [number, number][];
  targets: Target<unknown>[];
}

function path(value: unknown): number[] | undefined {
  return Array.isArray(value) && value.every(index => Number.isSafeInteger(index) && index >= 0) ? value as number[] : undefined;
}

function target<T extends WordXmlTarget>(owner: T): [string, Target<T>] | undefined {
  const { locator, attributes } = owner, part = locator.part, start = path(locator.nodePath);
  if (typeof part !== 'string' || !start) return undefined;
  let kind: Target<T>['kind'], finish: number[] | undefined;
  if (attributes.sourceXmlKind === 'reserialized-fragment') {
    kind = 'fragment';
    finish = start;
  } else if (attributes.sourceXmlKind === 'reserialized-field-span') {
    const end = (attributes.sourceSpan as { end?: Record<string, unknown> } | undefined)?.end;
    kind = 'span';
    finish = end?.part === part ? path(end.nodePath) : undefined;
  } else if (attributes.sourceXmlKind === 'reserialized-bookmark-range') {
    kind = 'boundaries';
    finish = path(locator.endNodePath);
  } else return undefined;
  if (!finish) return undefined;
  let shared = 0;
  while (shared < start.length && shared < finish.length && start[shared] === finish[shared]) shared++;
  return [part, { owner, kind, start, finish, root: start.slice(0, shared) }];
}

function newTrie(): Trie {
  return { children: new Map(), keep: false, ranges: [], targets: [] };
}

function descend(trie: Trie, steps: readonly number[], from = 0, to = steps.length): Trie {
  for (let at = from; at < to; at++) {
    let next = trie.children.get(steps[at]!);
    if (!next) trie.children.set(steps[at]!, next = newTrie());
    trie = next;
  }
  return trie;
}

function plan<T>(root: Trie, item: Target<T>): void {
  const { start, finish } = item, shared = item.root.length;
  const top = descend(root, item.root);
  top.targets.push(item);
  descend(top, start, shared).keep = true;
  descend(top, finish, shared).keep = true;
  if (item.kind !== 'span') return;
  if (shared < start.length && shared < finish.length) top.ranges.push([start[shared]!, finish[shared]!]);
  for (let depth = shared + 1; depth < start.length; depth++) descend(top, start, shared, depth).ranges.push([start[depth]!, Infinity]);
  for (let depth = shared + 1; depth < finish.length; depth++) descend(top, finish, shared, depth).ranges.push([-1, finish[depth]!]);
}

function childAt(node: XmlNode, index: number): XmlNode | undefined {
  const direct = node.children[index];
  return direct?.index === index ? direct : node.children.find(child => child.index === index);
}

function nodeAt(node: XmlNode | undefined, steps: readonly number[], from: number): XmlNode | undefined {
  for (let at = from; node && at < steps.length; at++) node = childAt(node, steps[at]!);
  return node;
}

function serialize(item: Target<unknown>, top: XmlNode): string | undefined {
  const depth = item.root.length;
  const first = nodeAt(top, item.start, depth), last = nodeAt(top, item.finish, depth);
  if (!first || !last) return undefined;
  if (item.kind === 'fragment') return serializeXmlFragment(first);
  if (item.kind === 'span') return serializeXmlRange(top, item.start, item.finish);
  return `<docio:bookmarkRange xmlns:docio="${BINDING_NAMESPACE}">${serializeXmlFragment(first)}${serializeXmlFragment(last)}</docio:bookmarkRange>`;
}

export async function readSourceXml<T extends WordXmlTarget>(pkg: WordPackage, objects: Iterable<T>, maxBytes = Infinity): Promise<Map<T, string>> {
  let totalBytes = 0;
  const parts = new Map<string, Target<T>[]>(), found = new Map<T, string>();
  for (const object of objects) {
    const planned = target(object);
    if (!planned || !pkg.partMap.has(planned[0])) continue;
    const list = parts.get(planned[0]);
    if (list) list.push(planned[1]);
    else parts.set(planned[0], [planned[1]]);
  }
  for (const [part, targets] of parts) {
    const root = newTrie();
    for (const item of targets) plan(root, item);
    const states = new WeakMap<XmlNode, { trie: Trie; retained: boolean }>();
    let closed: XmlNode[] = [], remaining = targets.length;
    const resolve = (trie: Trie, node: XmlNode): void => {
      for (const item of trie.targets) {
        const xml = serialize(item, node);
        if (xml !== undefined) {
          totalBytes += Buffer.byteLength(xml);
          if (totalBytes > maxBytes) throw sizeBudgetError('Requested source XML exceeds its byte budget', totalBytes, maxBytes, { stage: 'export' });
          found.set(item.owner as T, xml);
        }
        remaining--;
      }
      for (const [index, next] of trie.children) {
        const child = childAt(node, index);
        if (child) resolve(next, child);
      }
    };
    const flush = (last: boolean): void => {
      if (!closed.length) return;
      for (const node of closed) resolve(states.get(node)!.trie, node);
      closed = [];
      if (!last && remaining <= 0) stopXml();
    };
    await pkg.stream(part, {
      open(node): XmlVisit {
        flush(false);
        const above = node.parent ? states.get(node.parent) : undefined;
        const trie = node.parent ? above?.trie.children.get(node.index) : root;
        if (above?.trie.ranges.some(([low, high]) => node.index > low && node.index < high)) return 'keep';
        if (!trie) return 'skip';
        const retained = above?.retained || trie.targets.length > 0;
        states.set(node, { trie, retained });
        return trie.keep ? 'keep' : retained ? 'select' : 'stream';
      },
      element(node) {
        if (states.has(node)) closed.push(node);
      },
      close() { flush(false); },
    });
    flush(true);
  }
  return found;
}
