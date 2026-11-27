import { createHash } from 'node:crypto';
import { DocumentError } from './errors.js';
import { OMML_NAMESPACES } from './office-math-omml-properties.js';
import type { Attributes, BuildIssue, BuildObject, BuildRepresentation, WordGraphBuilder } from './word-graph-builder.js';
import { planWordImage } from './word-images.js';
import type { WordImageLimits } from './word-images.js';
import { isWord } from './word-package.js';
import type { WordPackage } from './word-package.js';
import type { Materialized } from './word-symbols.js';
import { stripWordSpace } from './word-text-space.js';
import { attrLocal, comparePaths, eachNode, nodePath } from './word-xml.js';
import type { XmlNode } from './word-xml.js';

export interface OriginalFieldLimits {
  maxBindings: number;
  maxBindingWork: number;
  maxPictureBytes: number;
}
const DEFAULT_LIMITS: OriginalFieldLimits = { maxBindings: 200_000, maxBindingWork: 200_000, maxPictureBytes: 16 * 1024 * 1024 };

export interface OriginalDocument {
  legacy: Attributes;
  preparation?: Attributes;
  limits?: Partial<OriginalFieldLimits>;
}

const METHOD = 'original-field-bookmark-v1';
const BOOKMARK_NAME = /^dsh(?:Eq|Pic)_[a-f0-9]{24}$/;
const SHA256 = /^[a-f0-9]{64}$/;
const BOOKMARK_ID = /^(?:0|[1-9][0-9]*)$/;
const INTEGER = /^[+-]?[0-9]+$/;
const FIELD_ROUTE = /^body\/fields\/([1-9][0-9]*)$/;
const MAX_CP = 0x7fffffff;
const EMPTY_RUN_PROPERTIES = new Set([
  'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint',
  'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u',
  'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath',
]);
const HIDING_PROPERTIES = new Set(['rStyle', 'vanish', 'webHidden', 'specVanish']);

function isRecord(value: unknown): value is Attributes {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function record(value: unknown): Attributes {
  return isRecord(value) ? value : {};
}

function stated(value: unknown): boolean {
  if (Array.isArray(value)) return value.length > 0;
  if (isRecord(value)) { for (const _ in value) return true; return false; }
  return value !== undefined && value !== null && value !== false && value !== 0 && value !== '';
}

function sameValue(left: unknown, right: unknown): boolean {
  if (left === right) return true;
  if (Array.isArray(left)) return Array.isArray(right) && left.length === right.length && left.every((item, index) => sameValue(item, right[index]));
  if (!isRecord(left) || !isRecord(right)) return false;
  const keys = Object.keys(left);
  return keys.length === Object.keys(right).length && keys.every(key => key in right && sameValue(left[key], right[key]));
}

function blank(text: string): boolean {
  return !stripWordSpace(text);
}

function ownAttribute(node: XmlNode, name: string): string | undefined {
  const { attrs } = node;
  for (let at = 0; at < attrs.length; at += 2) {
    const written = attrs[at]!, colon = written.indexOf(':');
    if (colon > 0 && attrLocal(written) === name && node.scope.get(written.slice(0, colon)) === node.ns) return attrs[at + 1];
  }
  return undefined;
}

function onlyAttributes(node: XmlNode, names: readonly string[]): boolean {
  const { attrs } = node;
  for (let at = 0; at < attrs.length; at += 2) {
    const written = attrs[at]!, colon = written.indexOf(':');
    if (colon <= 0 || !names.includes(attrLocal(written)) || node.scope.get(written.slice(0, colon)) !== node.ns) return false;
  }
  return true;
}

function numericKey(value: string | undefined): string | undefined {
  if (value === undefined) return undefined;
  const text = value.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
  if (!INTEGER.test(text)) return undefined;
  const digits = text.replace(/^[+-]/, '').replace(/^0+/, '') || '0';
  return text.startsWith('-') && digits !== '0' ? `-${digits}` : digits;
}

function emptyProperties(properties: XmlNode): boolean {
  if (!isWord(properties, 'rPr') || !blank(properties.text) || !blank(properties.tail)) return false;
  return properties.children.every(property => isWord(property) && EMPTY_RUN_PROPERTIES.has(property.local)
    && !property.children.length && blank(property.text) && blank(property.tail));
}

function emptyRun(node: XmlNode): boolean {
  return isWord(node, 'r') && blank(node.text) && blank(node.tail) && node.children.length <= 1 && node.children.every(emptyProperties);
}

function runContent(node: XmlNode, hiding = true): XmlNode[] | undefined {
  if (!isWord(node, 'r') || !blank(node.text) || !blank(node.tail)) return undefined;
  const first = node.children[0];
  if (!first || !isWord(first, 'rPr')) return node.children;
  if (!hiding && first.children.some(property => HIDING_PROPERTIES.has(property.local))) return undefined;
  return emptyProperties(first) ? node.children.slice(1) : undefined;
}

function pictureRun(node: XmlNode): XmlNode | undefined {
  const content = runContent(node);
  return content?.length === 1 && isWord(content[0]) && (content[0]!.local === 'drawing' || content[0]!.local === 'pict') ? content[0] : undefined;
}

function delimiterRun(node: XmlNode): [string, XmlNode] | undefined {
  const content = runContent(node, false);
  const control = content?.length === 1 ? content[0]! : undefined;
  if (!control || !isWord(control, 'fldChar') || control.children.length || !blank(control.text) || !blank(control.tail)
    || control.attrs.length !== 2 || !onlyAttributes(control, ['fldCharType'])) return undefined;
  const kind = ownAttribute(control, 'fldCharType');
  return kind === 'separate' || kind === 'end' ? [kind, control] : undefined;
}

function count<K>(table: Map<K, number>, key: K): void {
  table.set(key, (table.get(key) ?? 0) + 1);
}

class Bookmarks {
  readonly starts = new Map<string, { count: number; id: string | undefined; node: XmlNode }>();
  readonly startIds = new Map<string | undefined, number>();
  readonly numericStartIds = new Map<string | undefined, number>();
  readonly endIds = new Map<string | undefined, number>();
  readonly numericEndIds = new Map<string | undefined, number>();

  constructor(private readonly names: ReadonlySet<string>) {}

  static async read(pkg: WordPackage, names: ReadonlySet<string>): Promise<Bookmarks> {
    const bookmarks = new Bookmarks(names);
    await pkg.stream(pkg.main, {
      open: node => !node.parent || !node.parent.parent && isWord(node, 'body') ? 'stream' : 'keep',
      element(node) { eachNode(node, item => bookmarks.visit(item)); },
    });
    return bookmarks;
  }

  private visit(node: XmlNode): void {
    if (isWord(node, 'bookmarkStart')) {
      const id = ownAttribute(node, 'id'), name = ownAttribute(node, 'name');
      count(this.startIds, id);
      count(this.numericStartIds, numericKey(id));
      if (name === undefined || !this.names.has(name)) return;
      const seen = this.starts.get(name);
      if (seen) seen.count++;
      else this.starts.set(name, { count: 1, id, node });
    } else if (isWord(node, 'bookmarkEnd')) {
      const id = ownAttribute(node, 'id');
      count(this.endIds, id);
      count(this.numericEndIds, numericKey(id));
    }
  }
}

class WorkBudget extends Error {}

function bitLength(value: number): number {
  return value ? 32 - Math.clz32(value) : 0;
}

function pathKey(part: unknown, path: readonly number[]): string {
  return `${String(part)}\u0000${path.join('/')}`;
}

function lowerBound(paths: readonly (readonly number[])[], path: readonly number[]): number {
  let low = 0, high = paths.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (comparePaths(paths[middle]!, path) < 0) low = middle + 1;
    else high = middle;
  }
  return low;
}

function upperBound(paths: readonly (readonly number[])[], path: readonly number[]): number {
  let low = 0, high = paths.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (comparePaths(paths[middle]!, path) <= 0) low = middle + 1;
    else high = middle;
  }
  return low;
}

class EmptyRanges {
  private readonly paragraphs = new Map<string, BuildObject[]>();
  private readonly intervals = new Map<string, { starts: number[][]; ends: number[][] }>();
  private readonly children = new Map<BuildObject, number[][] | undefined>();
  private readonly pending = new Map<BuildObject, [number[], string][]>();
  private nextField = 1;

  constructor(private readonly builder: WordGraphBuilder, private readonly work: Work) {
    work.spend(builder.objects.length);
    const spans = new Map<string, [number[], number[]][]>();
    for (const object of builder.objects) {
      const { locator, attributes } = object;
      if (object.kind === 'paragraph') {
        const key = pathKey(locator.part, locator.nodePath), list = this.paragraphs.get(key);
        if (list) list.push(object);
        else this.paragraphs.set(key, [object]);
      }
      const numbered = FIELD_ROUTE.exec(object.route);
      if (numbered) this.nextField = Math.max(this.nextField, Number(numbered[1]) + 1);
      if (object.kind !== 'field' || stated(attributes.normalizedFieldBinding)) continue;
      const last = record(record(attributes.sourceSpan).end);
      if (locator.part !== last.part) continue;
      const list = spans.get(locator.part);
      const span: [number[], number[]] = [locator.nodePath, Array.isArray(last.nodePath) ? last.nodePath as number[] : []];
      if (list) list.push(span);
      else spans.set(locator.part, [span]);
    }
    for (const [part, list] of spans) {
      work.spend(list.length * (bitLength(list.length) + 1));
      list.sort((left, right) => comparePaths(left[0], right[0]) || comparePaths(left[1], right[1]));
      const starts: number[][] = [], ends: number[][] = [];
      for (const [first, last] of list) {
        const reach = ends[ends.length - 1];
        starts.push(first);
        ends.push(reach && comparePaths(reach, last) > 0 ? reach : last);
      }
      this.intervals.set(part, { starts, ends });
    }
  }

  private insideField(part: string, path: readonly number[]): boolean {
    const spans = this.intervals.get(part);
    this.work.spend(bitLength(spans?.starts.length ?? 0) + 1);
    if (!spans) return false;
    const index = upperBound(spans.starts, path) - 1;
    return index >= 0 && comparePaths(spans.ends[index]!, path) >= 0;
  }

  private childPaths(paragraph: BuildObject, part: string, parentPath: readonly number[]): number[][] | undefined {
    if (this.children.has(paragraph)) return this.children.get(paragraph);
    this.work.spend(2 * paragraph.childIds.length + 1);
    let paths: number[][] | undefined = [], previous: number[] | undefined;
    const seen = new Set<string>();
    for (const id of paragraph.childIds) {
      const locator = this.builder.byId.get(id)?.locator, path = locator?.nodePath;
      if (seen.has(id) || !locator || locator.part !== part || !Array.isArray(path) || path.length <= parentPath.length
        || parentPath.some((step, index) => path[index] !== step) || previous && comparePaths(path, previous) < 0) {
        paths = undefined;
        break;
      }
      seen.add(id);
      paths.push(path);
      previous = path;
    }
    this.children.set(paragraph, paths);
    return paths;
  }

  insert(part: string, parentPath: number[], startPath: number[], endPath: number[], field: Attributes, sourceSha256: string): BuildObject | string {
    const { builder, work } = this;
    work.spend(1);
    const candidates = this.paragraphs.get(pathKey(part, parentPath)) ?? [];
    if (candidates.length !== 1) return 'empty-range-paragraph-not-unique';
    const paragraph = candidates[0]!, attributes = paragraph.attributes;
    if (stated(attributes.excludedFromDefault) || stated(attributes.revision) || stated(record(attributes.style).hidden)
      || !paragraph.route.startsWith('body/paragraphs/')) return 'empty-range-paragraph-not-visible-body';
    if (this.insideField(part, startPath) || this.insideField(part, endPath)) return 'empty-range-inside-normalized-field';
    const paths = this.childPaths(paragraph, part, parentPath);
    if (!paths) return 'empty-range-child-order-unverified';
    work.spend(bitLength(paths.length) + 1);
    const position = lowerBound(paths, startPath);
    if (position < paths.length && comparePaths(paths[position]!, endPath) <= 0) return 'empty-range-has-source-object';
    const sourceId = `src-original-eq-${createHash('sha256').update(`${sourceSha256}:${String(field.sourceId)}`).digest('hex').slice(0, 24)}`;
    if (builder.byId.has(sourceId)) return 'original-field-object-already-present';
    let pending = this.pending.get(paragraph);
    work.spend(2 * bitLength((pending?.length ?? 0) + 1) + 2);
    const object: BuildObject = { sourceId, kind: 'field', storyId: paragraph.storyId, parentId: paragraph.sourceId, route: `body/fields/${this.nextField++}`,
      locator: { kind: 'ooxml-bookmark-range', origin: 'normalized', part, nodePath: startPath, endNodePath: endPath },
      childIds: [], attributes: { fieldType: 'EQ', fieldClass: 'math', instruction: field.instruction ?? '',
        instructionRuns: structuredClone(field.instructionRuns ?? []), resultStatus: 'missing', disposition: 'unresolved',
        sourceXmlKind: 'reserialized-bookmark-range' }, representationIds: [], issueIds: [] };
    builder.objects.push(object);
    builder.byId.set(sourceId, object);
    if (!pending) this.pending.set(paragraph, pending = []);
    pending.push([startPath, sourceId]);
    return object;
  }

  merge(): void {
    for (const [paragraph, pending] of this.pending) {
      const paths = this.children.get(paragraph)!, original = paragraph.childIds, merged: string[] = [];
      pending.sort((left, right) => comparePaths(left[0], right[0]) || (left[1] < right[1] ? -1 : left[1] > right[1] ? 1 : 0));
      let index = 0;
      for (const [path, id] of pending) {
        while (index < paths.length && comparePaths(paths[index]!, path) < 0) merged.push(original[index++]!);
        merged.push(id);
      }
      for (; index < original.length; index++) merged.push(original[index]!);
      paragraph.childIds = merged;
    }
  }
}

class Work {
  constructor(public remaining: number) {}

  spend(amount: number): void {
    this.remaining -= amount;
    if (this.remaining < 0) throw new WorkBudget();
  }
}

class Unpublished extends Error {
  constructor(readonly detail: string, readonly code?: string) { super(detail); }
}

function digestKey(kind: unknown): string {
  return kind === 'eq-instruction' ? 'instructionSha256' : kind === 'cached-picture' ? 'pictureSha256' : 'streamSha256';
}

function validMappings(mappings: unknown, limit: number): mappings is Attributes[] {
  return Array.isArray(mappings) && mappings.length <= limit && mappings.every(item => {
    if (!isRecord(item) || typeof item.name !== 'string' || !BOOKMARK_NAME.test(item.name)) return false;
    const kind = 'sourceKind' in item ? item.sourceKind : 'ole-equation', digest = item[digestKey(item.sourceKind)];
    return typeof item.fieldSourceId === 'string' && [...item.fieldSourceId].length <= 256
      && [item.beginCp, item.endCpExclusive].every(cp => Number.isInteger(cp) && (cp as number) >= 0 && (cp as number) <= MAX_CP)
      && (kind === 'ole-equation' || kind === 'eq-instruction' || kind === 'cached-picture')
      && typeof digest === 'string' && SHA256.test(digest);
  });
}

async function planFieldPicture(field: Attributes, limits: OriginalFieldLimits, imageLimits: WordImageLimits, metafileRenderer: boolean) {
  const picture = record(field.picture);
  if (picture.status !== 'ready' || picture.mediaType !== 'image/png' || typeof picture.sha256 !== 'string' || !SHA256.test(picture.sha256)
    || [picture.width, picture.height, picture.byteLength].some(value => !Number.isInteger(value) || (value as number) < 1)
    || typeof picture.payloadBase64 !== 'string') throw new Unpublished('picture-metadata-invalid');
  const limit = limits.maxPictureBytes;
  if ((picture.byteLength as number) > limit || picture.payloadBase64.length > 4 * Math.floor((limit + 2) / 3)) {
    throw new Unpublished('picture-budget-exceeded', 'DOCUMENT_TOO_LARGE');
  }
  const payload = Buffer.from(picture.payloadBase64, 'base64');
  if (payload.toString('base64') !== picture.payloadBase64 || payload.length !== picture.byteLength
    || createHash('sha256').update(payload).digest('hex') !== picture.sha256) throw new Unpublished('picture-identity-mismatch');
  const plan = await planWordImage(payload, imageLimits, metafileRenderer);
  if (plan.status === 'too-large') throw new Unpublished('picture-budget-exceeded', 'DOCUMENT_TOO_LARGE');
  if (plan.status !== 'ready') throw new Unpublished('picture-undecodable');
  if (plan.width !== picture.width || plan.height !== picture.height) throw new Unpublished('picture-dimensions-mismatch');
  return plan;
}

export async function restoreOriginalFields(pkg: WordPackage, builder: WordGraphBuilder, original: OriginalDocument, sourceSha256: string,
  imageLimits: WordImageLimits, metafileRenderer: boolean, extra: Materialized): Promise<{ report: Attributes; bound: Set<BuildObject> }> {
  const limits = { ...DEFAULT_LIMITS, ...original.limits }, { legacy } = original, preparation = original.preparation ?? {};
  const fields = new Map<unknown, Attributes>();
  for (const field of (record(legacy.fieldEvidence).entries as unknown[] | undefined) ?? []) if (isRecord(field)) fields.set(field.sourceId, field);
  const bindings: Attributes[] = [], rejected: Attributes[] = [];
  const report: Attributes = { method: METHOD, preparedSha256: preparation.preparedSha256 ?? null, originalSha256: preparation.originalSha256 ?? null, bindings, rejected };
  const bound = new Set<BuildObject>();
  const reject = (binding: Attributes, reason: string): Attributes => {
    const entry: Attributes = { name: binding.name ?? null, fieldSourceId: binding.fieldSourceId ?? null, reason };
    rejected.push(entry);
    extra.issues.push({ id: `original-field-binding-${rejected.length}`, code: 'DOC_FIELD_BINDING_UNAVAILABLE', severity: 'warning', scope: 'document',
      message: 'An original field could not be bound unambiguously to normalized content; normalized reading is retained.',
      knownLoss: false, details: entry });
    return entry;
  };

  const mappings = 'mapping' in preparation ? preparation.mapping : [];
  if (preparation.schema !== 'doc-field-bookmarks-v1' || preparation.status !== 'prepared' || preparation.originalSha256 !== legacy.originalSha256) {
    if (stated(mappings)) reject({}, 'preparation-source-mismatch');
    return { report, bound };
  }
  if (!validMappings(mappings, limits.maxBindings)) {
    reject({}, 'binding-budget-or-shape');
    return { report, bound };
  }
  if (builder.byId.size !== builder.objects.length) {
    reject({}, 'normalized-object-identities-not-unique');
    return { report, bound };
  }
  const names = new Map<string, number>(), fieldIds = new Map<unknown, number>(), ranges = new Map<string, number>();
  const rangeKey = (binding: Attributes) => `${String(binding.beginCp)}\u0000${String(binding.endCpExclusive)}`;
  for (const binding of mappings) {
    count(names, (binding.name as string).toLowerCase());
    count(fieldIds, binding.fieldSourceId);
    count(ranges, rangeKey(binding));
  }
  if (!mappings.length) return { report, bound };
  const bookmarks = await Bookmarks.read(pkg, new Set(mappings.map(binding => binding.name as string)));
  const equations = new Map<string, BuildObject>(), drawings = new Map<string, BuildObject[]>();
  for (const object of builder.objects) {
    if (object.kind === 'equation') equations.set(pathKey(object.locator.part, object.locator.nodePath), object);
    const drawing = object.attributes.drawingLocator;
    if (!isRecord(drawing)) continue;
    const key = pathKey(drawing.part, Array.isArray(drawing.nodePath) ? drawing.nodePath as number[] : []), list = drawings.get(key);
    if (list) list.push(object);
    else drawings.set(key, [object]);
  }
  const work = new Work(limits.maxBindingWork);
  const paragraphEnds = new WeakMap<XmlNode, Map<string, XmlNode>>();
  let emptyRanges: EmptyRanges | undefined;
  const exhausted = (binding: Attributes, index: number): void => {
    reject(binding, 'binding-work-budget');
    report.unprocessedCount = mappings.length - index - 1;
  };

  for (const [index, binding] of mappings.entries()) {
    const field = fields.get(binding.fieldSourceId), name = binding.name as string;
    const equation = record(field?.equation), span = field && 'cachedResultCpRange' in field ? field.cachedResultCpRange : [];
    const originalEq = binding.sourceKind === 'eq-instruction', originalPicture = binding.sourceKind === 'cached-picture';
    const complete = stated(equation.text) && equation.status === 'ready' && equation.sourceCoverage === 'accounted' && !stated(equation.diagnostics);
    const cachedResult = (separator: unknown) => Array.isArray(span) && span.length === 2 && span[1] === (span[0] as number) + 1
      && typeof separator === 'number' && span[0] === separator + 1 && span[1] === field?.endCp;
    if (!field || !stated(field) || field.mappingStatus !== 'mapped' || field.currentViewAdmission !== 'accepted'
      || field.originalSha256 !== preparation.originalSha256 || binding.beginCp !== field.beginCp
      || binding.endCpExclusive !== (typeof field.endCp === 'number' ? field.endCp + 1 : -1) || stated(field.diagnostics)
      || names.get(name.toLowerCase()) !== 1 || fieldIds.get(binding.fieldSourceId) !== 1 || ranges.get(rangeKey(binding)) !== 1) {
      reject(binding, 'original-field-not-admitted-or-identity-mismatch');
      continue;
    }
    if (originalEq) {
      if (field.sourceKind !== 'eq-instruction' || field.fieldType !== 49 || stated(field.depth) || (field.separatorCp ?? null) !== null
        || binding.instructionSha256 !== field.instructionSha256) {
        reject(binding, 'original-eq-instruction-identity-mismatch');
        continue;
      }
    } else if (originalPicture) {
      const picture = record(field.picture), source = record(picture.provenance), role = record(source.displayRole);
      if (field.sourceKind !== 'cached-picture' || field.fieldType !== 35 || stated(field.depth) || !name.startsWith('dshPic_')
        || picture.status !== 'ready' || picture.mediaType !== 'image/png' || role.status !== 'verified' || role.role !== 'primary-display-pib'
        || binding.pictureSha256 !== picture.sha256 || !Number.isInteger(binding.picLocation) || (binding.picLocation as number) < 0
        || binding.picLocation !== source.picLocation || !Number.isInteger(field.separatorCp) || !cachedResult(field.separatorCp)) {
        reject(binding, 'original-picture-identity-mismatch');
        continue;
      }
    } else if (!complete || (binding.storagePath ?? null) !== (field.storagePath ?? null)
      || binding.streamSha256 !== record(equation.provenance).streamSha256 || !cachedResult('separatorCp' in field ? field.separatorCp : -2)) {
      reject(binding, 'original-field-not-admitted-or-identity-mismatch');
      continue;
    }

    const first = bookmarks.starts.get(name);
    if (first?.count !== 1) {
      reject(binding, 'bookmark-start-not-unique');
      continue;
    }
    const start = first.node, id = first.id;
    if (!id || !BOOKMARK_ID.test(id) || id.length > 10 || id.length === 10 && id > '2147483647' || bookmarks.startIds.get(id) !== 1
      || bookmarks.numericStartIds.get(id) !== 1 || bookmarks.numericEndIds.get(id) !== 1 || bookmarks.endIds.get(id) !== 1) {
      reject(binding, 'bookmark-pair-not-unique');
      continue;
    }
    const parent = start.parent;
    if (!parent || !isWord(parent, 'p') || !isWord(parent.parent, 'body') || !onlyAttributes(start, ['id', 'name'])) {
      reject(binding, 'bookmark-range-crosses-content-container');
      continue;
    }
    let ends = paragraphEnds.get(parent);
    if (!ends) {
      work.remaining -= parent.children.length;
      if (work.remaining < 0) { exhausted(binding, index); break; }
      ends = new Map();
      for (const child of parent.children) if (isWord(child, 'bookmarkEnd')) {
        const endId = ownAttribute(child, 'id');
        if (endId !== undefined) ends.set(endId, child);
      }
      paragraphEnds.set(parent, ends);
    }
    const end = ends.get(id);
    if (!end || !onlyAttributes(end, ['id'])) { reject(binding, 'bookmark-range-crosses-content-container'); continue; }
    if (start.index >= end.index) {
      reject(binding, 'bookmark-range-reversed');
      continue;
    }
    const enclosed = parent.children.slice(start.index + 1, end.index);
    for (const node of enclosed) {
      eachNode(node, () => { work.remaining--; });
      if (work.remaining < 0) break;
    }
    if (work.remaining < 0) {
      exhausted(binding, index);
      break;
    }
    const part = pkg.main, startPath = nodePath(start), endPath = nodePath(end);
    const proof = (object: BuildObject, kind: Attributes): Attributes => ({ status: 'bound', method: METHOD, bookmarkName: name, bookmarkId: id,
      startNodePath: startPath, endNodePath: endPath, normalizedLocator: structuredClone(object.locator),
      originalFieldLocator: structuredClone(field.locator ?? null), originalSha256: preparation.originalSha256,
      preparedSha256: preparation.preparedSha256 ?? null, normalizedSha256: sourceSha256, ...kind });

    if (originalPicture) {
      let substantive = enclosed.filter(node => !emptyRun(node)), controls: XmlNode[] | undefined;
      if (substantive.length === 3) {
        const opening = delimiterRun(substantive[0]!), closing = delimiterRun(substantive[2]!);
        if (opening?.[0] === 'separate' && closing?.[0] === 'end') {
          controls = [opening[1], closing[1]];
          substantive = [substantive[1]!];
        }
      }
      const drawing = substantive.length === 1 ? pictureRun(substantive[0]!) : undefined;
      if (!drawing || enclosed.some(node => !blank(node.tail))) {
        reject(binding, 'bookmark-range-is-not-one-picture');
        continue;
      }
      const matches = drawings.get(pathKey(part, nodePath(drawing))) ?? [];
      const object = matches.length === 1 ? matches[0]! : undefined, attributes = object?.attributes ?? {};
      if (!object || object.kind !== 'picture' || bound.has(object) || stated(attributes.excludedFromDefault) || !object.route.startsWith('body/pictures/')
        || stated(attributes.external) || attributes.relationshipStatus !== 'resolved' || typeof attributes.target !== 'string'
        || pkg.partMap.get(attributes.target)?.bytes !== 0) {
        reject(binding, 'picture-is-not-a-unique-visible-empty-media-object');
        continue;
      }
      if (controls && !pictureResultField(object, builder, controls, part, startPath)) {
        reject(binding, 'picture-result-field-is-not-uniquely-bound');
        continue;
      }
      const evidence = proof(object, { sourceKind: 'cached-picture', pictureSha256: binding.pictureSha256, picLocation: binding.picLocation });
      try {
        const plan = await planFieldPicture(field, limits, imageLimits, metafileRenderer);
        const picture = record(field.picture);
        const artifact: Attributes = { mediaType: 'image/png', width: plan.width, height: plan.height,
          source: { field: field.sourceId, backend: plan.backend }, ...plan.provenance };
        const preview = { id: `${object.sourceId}:original-field-preview`, sourceId: object.sourceId, ownerId: object.sourceId, kind: 'static-image',
          role: 'preview', origin: 'deterministic-transform', status: 'ready', execution: 'ready', admission: 'accepted', sourceCoverage: 'accounted',
          correctness: 'not-independently-verified', visualMatch: 'not-verified', artifact,
          provenance: { backend: 'original-doc-cached-picture', activation: 'none', sourceKind: 'cached-picture', originalSha256: field.originalSha256 ?? null,
            sourceField: structuredClone(field.locator ?? null), pictureSha256: picture.sha256, pictureSource: structuredClone(picture.provenance ?? {}),
            ...plan.provenance, normalizedCorrespondence: 'explicit-bookmark-bound', normalizationBinding: structuredClone(evidence) } };
        extra.representations.push(preview as unknown as BuildRepresentation);
        object.representationIds = [preview as unknown as BuildRepresentation, ...object.representationIds];
        Object.assign(object.attributes, { disposition: 'represented', image: artifact, originalField: structuredClone(field) });
        object.locator.originalField = structuredClone(field.locator ?? null);
        object.attributes.normalizedFieldBinding = structuredClone(evidence);
      } catch (error) {
        if (!(error instanceof Unpublished)) throw error;
        const entry = reject(binding, 'original-picture-publication-unavailable');
        entry.detail = error.detail;
        if (error.code) entry.code = error.code;
        continue;
      }
      bound.add(object);
      bindings.push({ fieldSourceId: field.sourceId, sourceId: object.sourceId, route: object.route, ...evidence });
      continue;
    }

    const maths = enclosed.filter(node => OMML_NAMESPACES.has(node.ns) && node.local === 'oMath');
    if (enclosed.some(node => !maths.includes(node) && !emptyRun(node)) || enclosed.some(node => !blank(node.tail))
      || maths.length !== (originalEq && !maths.length ? 0 : 1)) {
      reject(binding, 'bookmark-range-is-not-one-equation');
      continue;
    }
    let object: BuildObject | undefined;
    if (originalEq && !maths.length) {
      let placed: BuildObject | string;
      try {
        emptyRanges ??= new EmptyRanges(builder, work);
        placed = emptyRanges.insert(part, nodePath(parent), startPath, endPath, field, sourceSha256);
      } catch (error) {
        if (!(error instanceof WorkBudget)) throw error;
        exhausted(binding, index);
        break;
      }
      if (typeof placed === 'string') {
        reject(binding, placed);
        continue;
      }
      object = placed;
    } else {
      object = equations.get(pathKey(part, nodePath(maths[0]!)));
      if (!complete || !object || bound.has(object) || stated(object.attributes.excludedFromDefault) || !object.route.startsWith('body/equations/')) {
        reject(binding, 'equation-not-a-unique-visible-body-object');
        continue;
      }
    }
    const evidence = proof(object, originalEq ? { sourceKind: 'eq-instruction', instructionSha256: binding.instructionSha256 }
      : { streamSha256: binding.streamSha256 });
    const restored = structuredClone(equation);
    restored.provenance = { ...record(restored.provenance), normalizedCorrespondence: 'explicit-bookmark-bound', normalizationBinding: evidence };
    Object.assign(object.attributes, { disposition: complete ? 'represented' : 'unresolved', originalField: structuredClone(field),
      normalizedFieldBinding: evidence, embeddedMath: [restored] });
    object.locator.originalField = structuredClone(field.locator ?? null);
    if (complete) {
      const reading = { id: `${object.sourceId}:original-field-reading`, sourceId: object.sourceId, ownerId: object.sourceId, kind: 'latex', role: 'reading',
        status: 'ready', execution: 'ready', admission: 'accepted', sourceCoverage: 'accounted', correctness: 'not-independently-verified',
        text: equation.text, provenance: structuredClone(restored.provenance) } as unknown as BuildRepresentation;
      extra.representations.push(reading);
      object.representationIds = [reading, ...object.representationIds];
    } else {
      const partial = { id: `${object.sourceId}:original-eq-partial`, sourceId: object.sourceId, code: 'EQ_FIELD_PARTIAL', severity: 'warning',
        message: 'Original EQ source has no complete static interpretation; its explicit source position and instruction are retained.',
        knownLoss: true, details: { diagnostics: structuredClone(equation.diagnostics ?? []) } } as unknown as BuildIssue;
      extra.issues.push(partial);
      object.issueIds = [...object.issueIds, partial];
    }
    bound.add(object);
    bindings.push({ fieldSourceId: field.sourceId, sourceId: object.sourceId, route: object.route, ...evidence });
  }
  emptyRanges?.merge();
  return { report, bound };
}

function pictureResultField(object: BuildObject, builder: WordGraphBuilder, controls: readonly XmlNode[], part: string, startPath: readonly number[]): boolean {
  const owner = object.parentId === null ? undefined : builder.byId.get(object.parentId), attributes = owner?.attributes ?? {};
  const paragraph = owner?.parentId ? builder.byId.get(owner.parentId) : undefined;
  if (!owner || owner.kind !== 'field' || attributes.fieldType !== 'QUOTE' || stated(attributes.excludedFromDefault) || attributes.resultStatus !== 'saved'
    || attributes.sourceXmlCompleteness !== 'full-span' || stated(attributes.nestedFieldSourceIds) || stated(attributes.uninterpretedInstructionSourceIds)
    || paragraph?.kind !== 'paragraph' || stated(paragraph.attributes.excludedFromDefault)
    || !sameValue(attributes.resultSourceIds, [object.sourceId])) return false;
  const markers = Array.isArray(attributes.markers) ? attributes.markers as Attributes[] : [];
  if (markers.length !== 2) return false;
  for (const [index, control] of controls.entries()) {
    const marker = record(markers[index]);
    if (marker.part !== part || !sameValue(marker.nodePath, nodePath(control))) return false;
  }
  const span = record(attributes.sourceSpan), begin = record(span.start), beginPath = Array.isArray(begin.nodePath) ? begin.nodePath as number[] : [];
  const above = startPath.slice(0, -1);
  return begin.part === part && beginPath.length === startPath.length + 1 && paragraph.locator.part === part
    && sameValue(paragraph.locator.nodePath, above) && sameValue(beginPath.slice(0, -2), above)
    && beginPath[beginPath.length - 2]! < startPath[startPath.length - 1]! && sameValue(span.end ?? {}, markers[1]);
}
