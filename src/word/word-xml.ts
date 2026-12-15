import { createPlainXmlParser, pendingTokenLimit, XmlFeed } from '../xml-feed.js';
import type { XmlFailures } from '../xml-types.js';

const FLAT_PROPERTIES = /<((?:[A-Za-z_][\w.-]*:)?[pr]Pr)>(?:<[A-Za-z_][^<>]*\/>)+<\/\1>/g;

class WordXmlProperties<Node> {
  private readonly cache = new Map<string, { scope: object; node: Node }>();
  private readonly pattern = new RegExp(FLAT_PROPERTIES);
  private written = 0;
  private boundary = -1;

  constructor(private readonly parse: (text: string) => void, private readonly scope: () => object | undefined,
    private readonly snapshot: () => Node, private readonly replay: (template: Node) => void) {}

  tagEnded(position: number) { this.boundary = position; }

  private writeSax(text: string) {
    if (!text) return;
    this.written += text.length;
    this.parse(text);
  }

  write(text: string) {
    let start = 0;
    this.pattern.lastIndex = 0;
    for (let match: RegExpExecArray | null; (match = this.pattern.exec(text));) {
      const spelling = match[0];
      if (spelling.length > 2048) continue;
      this.writeSax(text.slice(start, match.index));
      start = this.pattern.lastIndex;
      const scope = this.written === this.boundary ? this.scope() : undefined;
      const cached = scope && this.cache.get(spelling);
      if (cached && cached.scope === scope) {
        this.replay(cached.node);
        continue;
      }
      this.writeSax(spelling);
      if (scope && this.scope() === scope && this.written === this.boundary) {
        if (this.cache.size >= 1024) this.cache.delete(this.cache.keys().next().value!);
        this.cache.set(spelling, { scope, node: this.snapshot() });
      }
    }
    this.writeSax(text.slice(start));
  }
}

export const XML_NAMESPACE = 'http://www.w3.org/XML/1998/namespace';
const XMLNS_NAMESPACE = 'http://www.w3.org/2000/xmlns/';

const NO_STRINGS: readonly string[] = Object.freeze([]);
const NO_CHILDREN = Object.freeze([]) as unknown as XmlNode[];

export type XmlScope = Pick<ReadonlyMap<string, string>, 'get' | typeof Symbol.iterator>;

class NamespaceBindings implements XmlScope {
  readonly #map: Map<string, string>;
  constructor(map: Map<string, string>) { this.#map = map; }
  get(prefix: string) { return this.#map.get(prefix); }
  [Symbol.iterator]() { return this.#map.entries(); }
}

export class XmlNode {
  declare propertyTemplate?: XmlNode;
  children: XmlNode[] = NO_CHILDREN;
  text = '';
  tail = '';

  constructor(
    readonly ns: string,
    readonly local: string,
    readonly qname: string,
    readonly attrs: readonly string[],
    readonly declared: readonly string[],
    readonly scope: XmlScope,
    public parent: XmlNode | undefined,
    readonly index: number,
  ) {}
}

export function attr(node: XmlNode | undefined, name: string): string | undefined {
  if (!node) return undefined;
  const { attrs } = node;
  for (let at = 0; at < attrs.length; at += 2) {
    const written = attrs[at]!;
    if (written === name) return attrs[at + 1];
    const colon = written.length - name.length - 1;
    if (colon > 0 && written.charCodeAt(colon) === 58 && written.endsWith(name)) return attrs[at + 1];
  }
  return undefined;
}

export function plainAttr(node: XmlNode, name: string): string | undefined {
  const { attrs } = node;
  for (let at = 0; at < attrs.length; at += 2) if (attrs[at] === name) return attrs[at + 1];
  return undefined;
}

export function qualifiedAttr(node: XmlNode, name: string, namespaces: ReadonlySet<string>): string | undefined {
  let value: string | undefined;
  for (let at = 0; at < node.attrs.length; at += 2) {
    const written = node.attrs[at]!, colon = written.indexOf(':');
    if (colon < 0 || written.slice(colon + 1) !== name || !namespaces.has(node.scope.get(written.slice(0, colon)) ?? '')) continue;
    if (value !== undefined) return undefined;
    value = node.attrs[at + 1];
  }
  return value;
}

export function attrLocal(written: string): string {
  const colon = written.indexOf(':');
  return colon < 0 ? written : written.slice(colon + 1);
}

export function clarkName(node: XmlNode): string {
  return node.ns ? `{${node.ns}}${node.local}` : node.local;
}

export function nodePath(node: XmlNode): number[] {
  let depth = 0;
  for (let at = node.parent; at; at = at.parent) depth++;
  const path = new Array<number>(depth);
  for (let at: XmlNode = node; at.parent; at = at.parent) path[--depth] = at.index;
  return path;
}

export function someNode(node: XmlNode, test: (node: XmlNode) => boolean): boolean {
  if (test(node)) return true;
  for (const child of node.children) if (someNode(child, test)) return true;
  return false;
}

export function eachNode(node: XmlNode, visit: (node: XmlNode) => void): void {
  visit(node);
  for (const child of node.children) eachNode(child, visit);
}

export function lastDescendant(node: XmlNode): XmlNode {
  let last = node;
  while (last.children.length) last = last.children[last.children.length - 1]!;
  return last;
}

interface ResolvedName { ns: string; local: string }

class Scope {
  private readonly elements = new Map<string, ResolvedName>();
  private readonly attributes = new Map<string, string>();

  readonly bindings: XmlScope;
  constructor(bindings: Map<string, string>, private readonly failures: XmlFailures) {
    this.bindings = new NamespaceBindings(bindings);
  }

  extend(declared: readonly string[]): Scope {
    const bindings = new Map(this.bindings);
    for (let at = 0; at < declared.length; at += 2) {
      const prefix = declared[at]!, uri = declared[at + 1]!;
      if (prefix === 'xmlns' || uri === XMLNS_NAMESPACE || (prefix === 'xml') !== (uri === XML_NAMESPACE)
        || prefix && !uri) {
        this.failures.corrupt('Office package XML has an invalid namespace declaration.');
      }
      bindings.set(prefix, uri);
    }
    return new Scope(bindings, this.failures);
  }

  private namespace(written: string, colon: number): string {
    const prefix = written.slice(0, colon);
    const uri = prefix === 'xml' ? XML_NAMESPACE : this.bindings.get(prefix);
    if (!uri || colon === written.length - 1 || written.indexOf(':', colon + 1) >= 0) {
      return this.failures.corrupt('Office package XML uses an undeclared namespace prefix or an invalid qualified name.');
    }
    return uri;
  }

  element(written: string): ResolvedName {
    let name = this.elements.get(written);
    if (!name) {
      const colon = written.indexOf(':');
      name = colon < 0 ? { ns: this.bindings.get('') ?? '', local: written }
        : { ns: this.namespace(written, colon), local: written.slice(colon + 1) };
      this.elements.set(written, name);
    }
    return name;
  }

  checkAttributes(attrs: readonly string[]): void {
    let first: string | undefined, others: string[] | undefined;
    for (let at = 0; at < attrs.length; at += 2) {
      const written = attrs[at]!;
      const colon = written.indexOf(':');
      if (colon < 0) continue;
      let expanded = this.attributes.get(written);
      if (expanded === undefined) {
        expanded = `${this.namespace(written, colon)}\u0000${written.slice(colon + 1)}`;
        this.attributes.set(written, expanded);
      }
      if (first === undefined) first = expanded;
      else if (expanded === first || others?.includes(expanded)) {
        this.failures.corrupt('Office package XML repeats an attribute.');
      } else (others ??= []).push(expanded);
    }
  }
}

export class XmlBudget {
  nodes = 0;

  constructor(
    readonly failures: XmlFailures,
    readonly maxNodes: number,
    readonly maxDepth: number,
    readonly maxTextChars: number,
  ) {}
}

export type XmlVisit = 'keep' | 'stream' | 'select' | 'skip';

export interface XmlVisitor {
  open(node: XmlNode): XmlVisit;
  element?(node: XmlNode): void;
  close?(node: XmlNode): void;
}

const STOP = Symbol('stop reading XML');

export function stopXml(): never {
  throw STOP;
}

const KEEP = 0, STREAM = 1, SELECT = 2;
const MODES: Record<Exclude<XmlVisit, 'skip'>, number> = { keep: KEEP, stream: STREAM, select: SELECT };

export async function readXml(source: AsyncIterable<Uint8Array>, budget: XmlBudget, visitor: XmlVisitor,
  onBytes?: (count: number) => void, afterChunk?: () => Promise<void> | undefined, cacheProperties = false): Promise<boolean> {
  const { failures } = budget;
  const parser = createPlainXmlParser();
  const savedModes: number[] = [], savedCounts: number[] = [], savedScopes: Scope[] = [];
  let scope = new Scope(new Map(), failures);
  let current: XmlNode | undefined, mode = STREAM, count = 0, last: XmlNode | undefined;
  let depth = 0, skipped = 0, textChars = 0;
  const copy = (n: XmlNode, parent: XmlNode | undefined, index: number) =>
    new XmlNode(n.ns, n.local, n.qname, n.attrs, n.declared, n.scope, parent, index);
  function copyProperties(n: XmlNode, parent: XmlNode | undefined, index: number) {
    const root = copy(n, parent, index);
    root.children = n.children.map((child, i) => copy(child, root, i));
    return root;
  }
  const properties: WordXmlProperties<XmlNode> | undefined = cacheProperties ? new WordXmlProperties(
    text => parser.write(text), () => !skipped && mode === KEEP && current ? scope : undefined,
    () => copyProperties(last!, undefined, 0), template => {
      const nodes = template.children.length + 1;
      if (depth + 2 > budget.maxDepth) failures.tooLarge(`Word XML depth budget exceeded (actual=${depth + 2} levels; limit=${budget.maxDepth} levels).`);
      budget.nodes += nodes;
      if (budget.nodes > budget.maxNodes) failures.tooLarge(`Word XML node budget exceeded (actual=${budget.nodes} nodes; limit=${budget.maxNodes} nodes).`);
      last = copyProperties(template, current, count++);
      last.propertyTemplate = template;
      if (current!.children === NO_CHILDREN) current!.children = [last];
      else current!.children.push(last);
      textChars = 0;
      feed.pending = 0;
    }) : undefined;
  const feed: XmlFeed = new XmlFeed(parser, { failures, maxPendingChars: pendingTokenLimit(budget.maxTextChars), onBytes, afterChunk,
    ...(properties && { writeDecoded: (text: string) => properties.write(text) }) });

  parser.on('opentag', tag => {
    properties?.tagEnded(parser.position);
    feed.pending = 0;
    textChars = 0;
    if (++depth > budget.maxDepth) {
      failures.tooLarge(`Word XML depth budget exceeded (actual=${depth} levels; limit=${budget.maxDepth} levels).`);
    }
    if (++budget.nodes > budget.maxNodes) {
      failures.tooLarge(`Word XML node budget exceeded (actual=${budget.nodes} nodes; limit=${budget.maxNodes} nodes).`);
    }
    if (skipped) {
      skipped++;
      return;
    }
    let attrs = NO_STRINGS as string[], declared = NO_STRINGS as string[];
    const written = tag.attributes as Record<string, string>;
    for (const name in written) {
      const value = written[name]!;
      if (name.charCodeAt(0) === 120 && name.startsWith('xmlns') && (name.length === 5 || name.charCodeAt(5) === 58)) {
        if (declared === NO_STRINGS) declared = [name.slice(6), value];
        else declared.push(name.slice(6), value);
      } else if (attrs === NO_STRINGS) attrs = [name, value];
      else attrs.push(name, value);
    }
    const inner = declared === NO_STRINGS ? scope : scope.extend(declared);
    const name = inner.element(tag.name);
    if (attrs !== NO_STRINGS) inner.checkAttributes(attrs);
    const node = new XmlNode(name.ns, name.local, tag.name, attrs, declared, inner.bindings, current, count);
    let next = KEEP;
    if (mode !== KEEP) {
      const visit = visitor.open(node);
      if (visit === 'skip') {
        skipped = 1;
        return;
      }
      next = MODES[visit];
    }
    if (current && (mode === KEEP || mode === SELECT && next !== STREAM)) {
      if (current.children === NO_CHILDREN) current.children = [node];
      else current.children.push(node);
    }
    savedModes.push(mode);
    savedCounts.push(count);
    savedScopes.push(scope);
    current = node;
    mode = next;
    count = 0;
    last = undefined;
    scope = inner;
  });

  parser.on('closetag', () => {
    properties?.tagEnded(parser.position);
    feed.pending = 0;
    textChars = 0;
    depth--;
    if (skipped) {
      if (--skipped === 0) {
        count++;
        last = undefined;
      }
      return;
    }
    const node = current!, closed = mode;
    current = node.parent;
    mode = savedModes.pop()!;
    count = savedCounts.pop()! + 1;
    scope = savedScopes.pop()!;
    last = node;
    if (closed === STREAM) visitor.close?.(node);
    else if (mode === STREAM) visitor.element?.(node);
  });

  const characters = (value: string) => {
    feed.pending = 0;
    if (skipped || !current) return;
    textChars += value.length;
    if (textChars > budget.maxTextChars) {
      failures.tooLarge(`Word XML text node budget exceeded (actual=${textChars} characters; limit=${budget.maxTextChars} characters).`);
    }
    if (last) last.tail += value;
    else if (count === 0) current.text += value;
  };
  parser.on('text', characters);
  parser.on('cdata', characters);

  try { await feed.run(source); }
  catch (error) {
    if (error !== STOP) throw error;
    return false;
  }
  return true;
}

export async function readXmlTree(source: AsyncIterable<Uint8Array>, budget: XmlBudget): Promise<XmlNode> {
  let root: XmlNode | undefined;
  await readXml(source, budget, { open: () => 'keep', element(node) { root = node; } });
  return root ?? budget.failures.corrupt('Office package contains malformed XML.');
}

const TEXT_ESCAPES: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '\r': '&#13;' };
const ATTRIBUTE_ESCAPES: Record<string, string> = { ...TEXT_ESCAPES, '"': '&quot;', '\n': '&#10;', '\t': '&#9;' };

interface XmlOutput {
  push(...parts: string[]): void;
  escaped?(value: string, attribute: boolean): void;
  declarationPrefixes?: ReadonlySet<string>;
}

function escapePattern(attribute: boolean): RegExp {
  return attribute ? /[&<>"\r\n\t]/g : /[&<>\r]/g;
}

function writeEscaped(value: string, attribute: boolean, out: XmlOutput): void {
  if (out.escaped) {
    out.escaped(value, attribute);
    return;
  }
  const table = attribute ? ATTRIBUTE_ESCAPES : TEXT_ESCAPES;
  out.push(value.replace(escapePattern(attribute), character => table[character]!));
}

function writeAttribute(name: string, value: string, out: XmlOutput): void {
  out.push(' ', name, '="');
  writeEscaped(value, true, out);
  out.push('"');
}

function writeDeclaration(prefix: string, uri: string, seen: Set<string> | undefined, out: XmlOutput): void {
  if (out.declarationPrefixes && !out.declarationPrefixes.has(prefix)) return;
  if (seen) {
    if (seen.has(prefix)) return;
    seen.add(prefix);
  }
  writeAttribute(prefix ? `xmlns:${prefix}` : 'xmlns', uri, out);
}

function writeDeclarations(declared: readonly string[], seen: Set<string> | undefined, out: XmlOutput): void {
  for (let at = 0; at < declared.length; at += 2) writeDeclaration(declared[at]!, declared[at + 1]!, seen, out);
}

function writeScope(node: XmlNode, out: XmlOutput): void {
  const seen = new Set<string>(['xml']);
  writeDeclarations(node.declared, seen, out);
  const colon = node.qname.indexOf(':');
  if (node.ns) writeDeclaration(colon < 0 ? '' : node.qname.slice(0, colon), node.ns, seen, out);
  const { attrs } = node;
  for (let at = 0; at < attrs.length; at += 2) {
    const written = attrs[at]!, separator = written.indexOf(':');
    if (separator > 0) {
      const prefix = written.slice(0, separator);
      writeDeclaration(prefix, node.scope.get(prefix) ?? '', seen, out);
    }
  }
  for (let at = node.parent; at; at = at.parent) writeDeclarations(at.declared, seen, out);
}

function writeStart(node: XmlNode, inherit: boolean, out: XmlOutput): void {
  out.push('<', node.qname);
  if (inherit) writeScope(node, out);
  else writeDeclarations(node.declared, undefined, out);
  const { attrs } = node;
  for (let at = 0; at < attrs.length; at += 2) writeAttribute(attrs[at]!, attrs[at + 1]!, out);
}

function writeOpen(node: XmlNode, inherit: boolean, out: XmlOutput): boolean {
  writeStart(node, inherit, out);
  if (!node.children.length && !node.text) {
    out.push('/>');
    return false;
  }
  out.push('>');
  if (node.text) writeEscaped(node.text, false, out);
  return true;
}

function writeNode(node: XmlNode, inherit: boolean, out: XmlOutput): void {
  if (!writeOpen(node, inherit, out)) return;
  const stack = [{ node, next: 0 }];
  while (stack.length) {
    const frame = stack[stack.length - 1]!, child = frame.node.children[frame.next++];
    if (child) {
      if (writeOpen(child, false, out)) stack.push({ node: child, next: 0 });
      else if (child.tail) writeEscaped(child.tail, false, out);
    } else {
      out.push('</', frame.node.qname, '>');
      stack.pop();
      if (stack.length && frame.node.tail) writeEscaped(frame.node.tail, false, out);
    }
  }
}

function writeFragment(node: XmlNode, includeTail: boolean, out: XmlOutput): void {
  writeNode(node, true, out);
  if (includeTail && node.tail) writeEscaped(node.tail, false, out);
}

function qnamePrefixes(root: XmlNode): Set<string> {
  const prefixes = new Set<string>();
  eachNode(root, node => {
    const separator = node.qname.indexOf(':');
    prefixes.add(separator < 0 ? '' : node.qname.slice(0, separator));
    for (let at = 0; at < node.attrs.length; at += 2) {
      const name = node.attrs[at]!, colon = name.indexOf(':');
      if (colon > 0) prefixes.add(name.slice(0, colon));
    }
  });
  return prefixes;
}

export function serializeXmlFragment(node: XmlNode, includeTail = true, namespaces: 'complete' | 'qnames' = 'complete'): string {
  const out: string[] = [];
  const output: XmlOutput = namespaces === 'qnames'
    ? { push(...parts) { out.push(...parts); }, declarationPrefixes: qnamePrefixes(node) }
    : out;
  writeFragment(node, includeTail, output);
  return out.join('');
}

const BYTE_LIMIT = Symbol('XML byte limit');

export function xmlFragmentExceedsByteLimit(node: XmlNode, maxBytes: number, includeTail = true): boolean {
  let bytes = 0;
  function add(count: number): void {
    bytes += count;
    if (bytes > maxBytes) throw BYTE_LIMIT;
  }
  const out: XmlOutput = {
    push(...parts) { for (const part of parts) add(Buffer.byteLength(part)); },
    escaped(value, attribute) {
      add(Buffer.byteLength(value));
      const table = attribute ? ATTRIBUTE_ESCAPES : TEXT_ESCAPES;
      for (const [character] of value.matchAll(escapePattern(attribute))) add(table[character!]!.length - 1);
    },
  };
  try {
    writeFragment(node, includeTail, out);
  } catch (error) {
    if (error !== BYTE_LIMIT) throw error;
    return true;
  }
  return false;
}

export function comparePaths(a: readonly number[], b: readonly number[]): number {
  const shared = Math.min(a.length, b.length);
  for (let at = 0; at < shared; at++) if (a[at] !== b[at]) return a[at]! - b[at]!;
  return a.length - b.length;
}

function isPathPrefix(prefix: readonly number[], path: readonly number[]): boolean {
  if (prefix.length > path.length) return false;
  for (let at = 0; at < prefix.length; at++) if (prefix[at] !== path[at]) return false;
  return true;
}

function writeRange(node: XmlNode, path: number[], top: boolean, start: readonly number[], finish: readonly number[], out: string[]): void {
  const inside = comparePaths(start, path) <= 0 && (comparePaths(path, finish) <= 0 || isPathPrefix(finish, path));
  if (inside && !top && comparePaths(path, finish) < 0 && !isPathPrefix(path, finish)) {
    writeNode(node, false, out);
    return;
  }
  writeStart(node, top, out);
  const mark = out.length;
  out.push('>');
  if (inside && node.text) writeEscaped(node.text, false, out);
  for (const child of node.children) {
    path.push(child.index);
    const within = comparePaths(start, path) <= 0 && (comparePaths(path, finish) <= 0 || isPathPrefix(finish, path));
    if (within || isPathPrefix(path, start) || isPathPrefix(path, finish)) {
      writeRange(child, path, false, start, finish, out);
      if (within && child.tail && comparePaths(path, finish) < 0) writeEscaped(child.tail, false, out);
    }
    path.pop();
  }
  if (out.length === mark + 1) out[mark] = '/>';
  else out.push('</', node.qname, '>');
}

export function serializeXmlRange(root: XmlNode, start: readonly number[], finish: readonly number[]): string {
  const out: string[] = [];
  writeRange(root, nodePath(root), true, start, finish, out);
  return out.join('');
}
