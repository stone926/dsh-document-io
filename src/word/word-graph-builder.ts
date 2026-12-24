import { wordGroup } from './word-routes.js';
import { hash } from 'node:crypto';
import { DocumentError } from '../errors.js';
import { isWordOmmlMetadata, OMML_NAMESPACES } from '../office/office-math-omml-properties.js';
import type { WordOmmlEmbeddedMath } from '../office/office-math-omml.js';
import { MAX_MATH_WMF_BYTES, wmfPictureFormula } from '../office/office-wmf-reading.js';
import { canonicalSymbolFont, isPua } from '../font/symbol-maps.js';
import { Interner } from '../value-interner.js';
import { staticWordHyperlink } from './word-hyperlink.js';
import { directWordCellBackground } from './word-cell-shading.js';
import { integer, WordContext } from './word-context.js';
import type { WordStyle } from './word-context.js';
import { EMBEDDED_OBJECT_LIMIT, readEmbeddedObject } from './word-embedded-object.js';
import { equationHash } from './word-equation-stream.js';
import { decodeWordFontSymbol, explicitWordSymbolCode } from './word-fonts.js';
import { isWord, wordChild, wordFailures, WORD_NAMESPACES } from './word-package.js';
import type { WordPackage } from './word-package.js';
import { hasNonspace, stripWordSpace, wordTokens } from './word-text-space.js';
import { attr, clarkName, eachNode, nodePath, qualifiedAttr, someNode } from './word-xml.js';
import { interpretWordOmml, type WordOmmlResult } from './word-omml.js';
import { wordSymbolSource } from './word-symbols.js';
import type { XmlNode } from './word-xml.js';

export const MARKUP_COMPATIBILITY = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export const VML_NAMESPACE = 'urn:schemas-microsoft-com:vml';
export const DRAWING_NAMESPACES: ReadonlySet<string> = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main',
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', 'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing',
  'http://schemas.openxmlformats.org/drawingml/2006/picture', 'http://purl.oclc.org/ooxml/drawingml/picture',
  VML_NAMESPACE, 'urn:schemas-microsoft-com:office:office',
]);
export const WORD_CANVAS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';
const SUPPORTED_NAMESPACES: ReadonlySet<string> = new Set([...WORD_NAMESPACES, ...OMML_NAMESPACES, ...DRAWING_NAMESPACES, MARKUP_COMPATIBILITY]);

export type Attributes = Record<string, unknown>;
export interface Locator {
  kind: 'ooxml' | 'ooxml-bookmark-range'; origin: string; part: string; nodePath: number[];
  endNodePath?: number[]; originalField?: unknown;
}

export interface BuildIssue { id: string; code: string; severity: string; message: string; scope: string; knownLoss: boolean; [key: string]: unknown }
export interface BuildRepresentation {
  id: string; sourceId: string; ownerId: string; kind: string; role: string; origin: string; status: string;
  execution: string; admission: string; sourceCoverage: string; correctness: string; visualMatch: string;
  issueIds: readonly BuildIssue[]; provenance: Record<string, unknown>; text?: string; artifact?: Attributes;
  [key: string]: unknown;
}
export interface BuildObject {
  sourceId: string; kind: string; storyId: string; parentId: string | null; route: string; locator: Locator;
  childIds: string[]; attributes: Attributes; representationIds: BuildRepresentation[]; issueIds: BuildIssue[];
}
export interface BuildStory {
  id: string; kind: string; route: string; part: string; rootIds: string[]; locator: Locator; attributes: Attributes;
}

interface FieldFrame {
  object: BuildObject; container: BuildObject; result: boolean; scopeId: string | null;
  length: number;
}

export class StoryState {
  readonly counters = new Map<string, number>();
  readonly fields: FieldFrame[] = [];
  walked = true;
  constructor(readonly value: BuildStory) {}
}

export interface WalkContext {
  style: WordStyle; paragraphStyle: WordStyle; excluded: boolean;
  displayMath?: boolean; conditionalTableStyle?: boolean; revision?: Attributes;
}

export interface EqJob {
  object: BuildObject; instruction: string; runs: Attributes[] | null;
  structureUnresolved: boolean;
  source: BuildRepresentation; latex: BuildRepresentation; issue: BuildIssue;
}

const NO_IDS = Object.freeze([]) as unknown as never[];
const NO_ISSUES: readonly BuildIssue[] = NO_IDS;
const SOURCE_READER = Object.freeze({ backend: 'word-source-reader' });
const FIELD_CONTENT = new Set(['field', 'text', 'symbol', 'equation', 'picture', 'drawing', 'object', 'note', 'textbox', 'unresolved', 'table']);
const FIELD_RESULT = new Set(['text', 'symbol', 'equation', 'picture', 'drawing', 'object', 'note', 'textbox', 'unresolved', 'table']);
const UNINTERPRETED_INSTRUCTION = new Set(['symbol', 'equation', 'picture', 'drawing', 'object', 'note', 'textbox', 'unresolved', 'table', 'field', 'content-control']);
const PROPERTY_ELEMENTS = new Set(['pPr', 'rPr', 'tblPr', 'tblPrEx', 'tblGrid', 'tcPr', 'trPr', 'sectPr', 'sdtPr', 'sdtEndPr', 'smartTagPr']);
const TEXT_ELEMENTS = new Map<string, string | undefined>([
  ['t', undefined], ['delText', undefined], ['instrText', undefined], ['delInstrText', undefined],
  ['tab', '\t'], ['br', '\n'], ['cr', '\n'], ['noBreakHyphen', '‑'], ['softHyphen', '­'],
]);
const EQ_SYMBOL_PLACEHOLDER = '\\text{[symbol]}';
const TRANSPARENT_ELEMENTS = new Set(['sdtContent', 'customXml', 'smartTag', 'dir', 'bdo']);
const MARKER_ELEMENTS = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'moveFromRangeStart',
  'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd', 'proofErr', 'permStart', 'permEnd', 'lastRenderedPageBreak',
  'footnoteRef', 'endnoteRef', 'annotationRef']);

export function isWordMarker(node: XmlNode): boolean {
  return isWord(node) && MARKER_ELEMENTS.has(node.local);
}
const CONTENT_ELEMENTS = new Set(['t', 'delText', 'instrText', 'delInstrText', 'sym', 'txbxContent', 'drawing', 'pict', 'object',
  'altChunk', 'p', 'tbl', 'fldSimple', 'fldChar', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen']);
const FIELD_CLASSES: Record<string, string> = {
  EQ: 'math', '=': 'numbering', SEQ: 'numbering', AUTONUM: 'numbering', AUTONUMLGL: 'numbering', AUTONUMOUT: 'numbering',
  PAGE: 'numbering', NUMPAGES: 'numbering', REF: 'cross-reference', PAGEREF: 'cross-reference', NOTEREF: 'cross-reference',
  INCLUDETEXT: 'external', INCLUDEPICTURE: 'external', DDE: 'external', DDEAUTO: 'external', LINK: 'external',
  DATABASE: 'external', RD: 'external', DATE: 'date', TIME: 'date', CREATEDATE: 'date', SAVEDATE: 'date', PRINTDATE: 'date',
  QUOTE: 'literal', HYPERLINK: 'hyperlink',
};
const HIDDEN_CONTROLS = /[\u0000-\u0008\u000b-\u001f\u007f؜‎‏‪-‮⁦-⁩]/g;

export function visibleControls(text: string): string {
  HIDDEN_CONTROLS.lastIndex = 0;
  return HIDDEN_CONTROLS.test(text)
    ? text.replace(HIDDEN_CONTROLS, character => `\\u${character.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}`)
    : text;
}

function classifyField(instruction: string): { fieldType: string; fieldClass: string } {
  const name = /^\s*([A-Za-z]+|=)/.exec(instruction)?.[1]?.toUpperCase() ?? '';
  return { fieldType: name, fieldClass: FIELD_CLASSES[name] ?? 'unknown' };
}

function tooLarge(label: string, actual: number, limit: number, unit: string): never {
  throw new DocumentError('DOCUMENT_TOO_LARGE', `${label} budget exceeded (actual=${actual} ${unit}; limit=${limit} ${unit}).`,
    { stage: 'inspect', actual, limit, unit });
}

class StylePool {
  private readonly styles = new Interner<WordStyle>(65_536, 8192);

  finalize(style: WordStyle): WordStyle {
    if (style.numbering !== undefined) return style;
    const pooled = this.styles.canonical(style);
    freeze(pooled);
    return pooled;
  }
}

function freeze(value: unknown): void {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return;
  Object.freeze(value);
  for (const item of Object.values(value)) freeze(item);
}

function parseWordBoolFlag(node: XmlNode | undefined): boolean | undefined {
  if (!node) return undefined;
  const raw = attr(node, 'val');
  if (raw === undefined) return true;
  if (/^(?:1|true|on)$/iu.test(raw)) return true;
  if (/^(?:0|false|off)$/iu.test(raw)) return false;
  return undefined;
}

function extractSdtControl(properties: XmlNode | undefined): Attributes | undefined {
  if (!properties) return undefined;
  const alias = attr(wordChild(properties, 'alias'), 'val')?.trim() || undefined;
  const tag = attr(wordChild(properties, 'tag'), 'val')?.trim() || undefined;
  const checkbox = properties.children.find(child => child.local === 'checkbox');
  if (checkbox) {
    const checkedNode = checkbox.children.find(child => child.local === 'checked');
    const checked = parseWordBoolFlag(checkedNode) ?? false;
    return { kind: 'checkbox', checked, ...(alias ? { alias } : {}), ...(tag ? { tag } : {}) };
  }
  const date = wordChild(properties, 'date');
  if (date) {
    const fullDate = attr(date, 'fullDate')?.trim() || undefined;
    return { kind: 'date', ...(fullDate ? { fullDate } : {}), ...(alias ? { alias } : {}), ...(tag ? { tag } : {}) };
  }
  const dropdown = wordChild(properties, 'dropDownList') ?? wordChild(properties, 'comboBox');
  if (dropdown) {
    const options: { displayText?: string; value?: string }[] = [];
    for (const item of dropdown.children) {
      if (!isWord(item, 'listItem')) continue;
      if (options.length >= 100) break;
      const displayText = attr(item, 'displayText')?.trim() || undefined;
      const value = attr(item, 'value')?.trim() || undefined;
      if (displayText || value) options.push({ ...(displayText ? { displayText } : {}), ...(value ? { value } : {}) });
    }
    return {
      kind: dropdown.local === 'comboBox' ? 'combobox' : 'dropdown',
      ...(options.length ? { options } : {}),
      ...(alias ? { alias } : {}),
      ...(tag ? { tag } : {}),
    };
  }
  if (wordChild(properties, 'docPartObj') || wordChild(properties, 'group')) return;
  const input = ['text', 'richText', 'picture', 'docPartList'].find(name => wordChild(properties, name));
  if (alias || tag || input || wordChild(properties, 'placeholder') || wordChild(properties, 'dataBinding')) {
    const kind = input === 'docPartList' ? 'gallery' : input === 'richText' ? 'rich text' : input ?? 'generic';
    return { kind, ...(alias ? { alias } : {}), ...(tag ? { tag } : {}) };
  }
  return undefined;
}

function extractLegacyFormField(fldCharElement: XmlNode): Attributes | undefined {
  const ffData = wordChild(fldCharElement, 'ffData');
  if (!ffData) return undefined;
  const name = attr(wordChild(ffData, 'name'), 'val')?.trim() || undefined;
  if (wordChild(ffData, 'textInput')) return { kind: 'text', ...(name ? { name } : {}) };
  const checkBox = wordChild(ffData, 'checkBox');
  if (checkBox) {
    const checked = parseWordBoolFlag(wordChild(checkBox, 'checked'))
      ?? parseWordBoolFlag(wordChild(checkBox, 'default'))
      ?? false;
    return { kind: 'checkbox', checked, ...(name ? { name } : {}) };
  }
  const ddList = wordChild(ffData, 'ddList');
  if (ddList) {
    const options: string[] = [];
    for (const item of ddList.children) {
      if (!isWord(item, 'listEntry')) continue;
      if (options.length >= 100) break;
      const val = attr(item, 'val');
      if (val !== undefined) options.push(val);
    }
    const rawIdx = attr(wordChild(ddList, 'result'), 'val') ?? attr(wordChild(ddList, 'default'), 'val') ?? '0';
    const selectedIndex = /^\d+$/.test(rawIdx) ? Number(rawIdx) : 0;
    const selectedText = options[selectedIndex];
    return {
      kind: 'dropdown',
      selectedIndex,
      ...(selectedText !== undefined ? { selectedText } : {}),
      ...(options.length ? { options } : {}),
      ...(name ? { name } : {}),
    };
  }
  return undefined;
}

export interface DrawingReader {
  drawing(builder: WordGraphBuilder, element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void;
}

export class WordGraphBuilder {
  readonly stories: BuildStory[] = [];
  readonly objects: BuildObject[] = [];
  readonly representations: BuildRepresentation[] = [];
  readonly issues: BuildIssue[] = [];
  readonly branches: Attributes[] = [];
  readonly metadata: Attributes[] = [];
  readonly byId = new Map<string, BuildObject>();
  readonly usedParts = new Set<string>();
  readonly eqJobs: EqJob[] = [];
  readonly equationJobs: { object: BuildObject; omml: WordOmmlResult }[] = [];
  readonly notes: BuildObject[] = [];
  private savedPageBreaks = 0;
  private readonly bodySavedPageObjects: BuildObject[] = [];
  readonly dropped = new Set<object>();
  part = '';
  context = new WordContext();
  private readonly storyKeys = new Map<string, StoryState>();
  private readonly storyCounts = new Map<string, number>();
  private readonly cellCounts = new Map<string, number>();
  private readonly branchChoices = new WeakMap<XmlNode, XmlNode | null>();
  private readonly styles = new StylePool();
  private drainedObjects = 0;
  private idPrefix = '';

  constructor(readonly pkg: Pick<WordPackage, 'partMap' | 'relationships'> & Partial<Pick<WordPackage, 'bytesSync'>>, readonly origin: string, private readonly maxObjects: number,
    private readonly drawings: DrawingReader, private readonly retainStoryEvidence = true) {}

  drainReadingBatch(active: StoryState | undefined): void {
    this.drainedObjects += this.objects.length;
    this.stories.length = 0;
    if (active) {
      this.stories.push(active.value);
      active.value.rootIds.length = 0;
    }
    for (const [key, story] of this.storyKeys) {
      if (story === active) continue;
      story.value.rootIds.length = 0;
      story.fields.length = 0;
      this.context.forgetStory(story.value.id);
      if (story.value.kind !== 'header' && story.value.kind !== 'footer') this.storyKeys.delete(key);
    }
    this.byId.clear();
    this.cellCounts.clear();
    for (const list of [this.objects, this.representations, this.issues, this.branches, this.metadata,
      this.eqJobs, this.equationJobs, this.notes]) list.length = 0;
    this.dropped.clear();
    this.context.releaseReadingCaches();
  }

  recordPlainParagraph(story: StoryState, texts: number): void {
    const count = 1 + texts;
    if (this.drainedObjects + this.objects.length + count > this.maxObjects) {
      tooLarge('Word graph object', this.maxObjects + 1, this.maxObjects, 'objects');
    }
    this.drainedObjects += count;
    story.counters.set('paragraph', (story.counters.get('paragraph') ?? 0) + 1);
    story.counters.set('text', (story.counters.get('text') ?? 0) + texts);
  }

  enterPart(part: string): void {
    this.part = part;
    this.idPrefix = `${this.origin}\u0000${part}\u0000`;
  }

  locator(element: XmlNode): Locator {
    return { kind: 'ooxml', origin: this.origin, part: this.part, nodePath: nodePath(element) };
  }

  unsupportedMustUnderstand(element: XmlNode): boolean {
    const required = attr(element, 'MustUnderstand');
    return required !== undefined && wordTokens(required).some(prefix => !SUPPORTED_NAMESPACES.has(element.scope.get(prefix) ?? ''));
  }

  issue(object: BuildObject | null, code: string, message: string,
    options: { scope?: string; knownLoss?: boolean; fallback?: boolean } = {}): BuildIssue {
    const issue: BuildIssue = { id: '', code, severity: 'warning', message, scope: options.scope ?? 'object', knownLoss: options.knownLoss ?? false };
    if (object) {
      issue.sourceId = object.sourceId;
      issue.source = object.locator;
      if (object.issueIds === NO_IDS) object.issueIds = [issue];
      else object.issueIds.push(issue);
    }
    if (options.fallback !== false) issue.fallback = { kind: 'layout-index' };
    this.issues.push(issue);
    return issue;
  }

  representation(object: BuildObject, text?: string, artifact?: Attributes): BuildRepresentation {
    const representation: BuildRepresentation = {
      id: '', sourceId: object.sourceId, ownerId: object.sourceId, kind: artifact ? 'static-image' : 'text',
      role: artifact ? 'preview' : 'reading', origin: artifact ? 'source-copy' : 'deterministic-transform',
      status: 'ready', execution: 'ready', admission: 'accepted', sourceCoverage: 'accounted',
      correctness: 'not-independently-verified', visualMatch: artifact ? 'not-verified' : 'not-applicable',
      issueIds: NO_ISSUES, provenance: artifact ? { backend: 'word-source-reader' } : SOURCE_READER,
    };
    if (text !== undefined) representation.text = text;
    if (artifact) representation.artifact = artifact;
    this.representations.push(representation);
    if (object.representationIds === NO_IDS) object.representationIds = [representation];
    else object.representationIds.push(representation);
    return representation;
  }

  object(element: XmlNode, kind: string, story: StoryState, parent: BuildObject | null, attributes: Attributes = {},
    evidence = false, identity?: string): BuildObject {
    const countSoFar = this.drainedObjects + this.byId.size;
    if (countSoFar >= this.maxObjects) tooLarge('Word graph object', countSoFar + 1, this.maxObjects, 'objects');
    const path = nodePath(element);
    const sourceId = `src-${hash('sha256', `${this.idPrefix}${path.join('/')}\u0000${kind}${identity ? `\u0000${identity}` : ''}`, 'hex').slice(0, 24)}`;
    if (this.byId.has(sourceId)) wordFailures.corrupt('Word walker duplicated a source occurrence.');
    // Reserve ordinals before resolving which drawings own a structured reading.
    const key = kind === 'picture' ? 'figure' : kind;
    const count = (story.counters.get(key) ?? 0) + 1;
    story.counters.set(key, count);
    if (kind === 'drawing' || kind === 'object') {
      const index = (story.counters.get('figure') ?? 0) + 1;
      story.counters.set('figure', index);
      attributes.figureIndex = index;
    }
    let route = `${story.value.route}/${wordGroup(kind)}/${count}`;
    if (kind === 'cell' && parent) {
      const tableId = attributes.tableId as string, cell = (this.cellCounts.get(tableId) ?? 0) + 1;
      this.cellCounts.set(tableId, cell);
      route = `${this.byId.get(tableId)!.route}/cells/${cell}`;
    }
    const stack = story.fields;
    if (stack.length) {
      if (FIELD_CONTENT.has(kind) && stack.some(frame => frame.object.attributes.excludedFromDefault)) {
        attributes.excludedFromDefault = true;
        if ('disposition' in attributes) attributes.disposition = 'excluded';
      }
      if (kind !== 'paragraph' && kind !== 'field-fragment' && stack.some(frame => !frame.result)) {
        attributes.fieldInstructionContext = true;
        attributes.excludedFromDefault = true;
        if ('disposition' in attributes) attributes.disposition = 'excluded';
        if (UNINTERPRETED_INSTRUCTION.has(kind)) {
          for (const frame of stack) {
            if (!frame.result) append(frame.object.attributes, 'uninterpretedInstructionSourceIds', sourceId);
          }
        }
      }
    }
    const value: BuildObject = { sourceId, kind, storyId: story.value.id, parentId: parent ? parent.sourceId : null, route,
      locator: { kind: 'ooxml', origin: this.origin, part: this.part, nodePath: path },
      childIds: NO_IDS, attributes, representationIds: NO_IDS, issueIds: NO_IDS };
    if (evidence) attributes.sourceXmlKind = 'reserialized-fragment';
    if (story.value.kind === 'body' && (kind === 'drawing' || kind === 'unresolved' || kind === 'picture')) {
      attributes.savedPage = this.savedPageBreaks + 1;
      this.bodySavedPageObjects.push(value);
    }
    this.objects.push(value);
    this.byId.set(sourceId, value);
    if (parent) {
      if (parent.childIds === NO_IDS) parent.childIds = [sourceId];
      else parent.childIds.push(sourceId);
    } else story.value.rootIds.push(sourceId);
    if (kind !== 'paragraph' && kind !== 'field-fragment') this.anchorFieldFragments(parent, value.locator, 'first-owned-source');
    if (stack.length && FIELD_RESULT.has(kind) && !attributes.fieldInstruction) {
      for (let at = stack.length - 1; at >= 0 && stack[at]!.result; at--) {
        const field = stack[at]!.object.attributes;
        field.resultStatus = 'saved';
        append(field, 'resultSourceIds', sourceId);
      }
    }
    return value;
  }

  private anchorFieldFragments(parent: BuildObject | null | undefined, locator: Locator, role: string, evidence?: Attributes): void {
    for (let ancestor = parent; ancestor && ancestor.kind === 'field-fragment';
      ancestor = ancestor.parentId === null ? undefined : this.byId.get(ancestor.parentId)) {
      if (!ancestor.attributes.locatorRole) {
        ancestor.locator = locator;
        ancestor.attributes.locatorRole = role;
        if (evidence) Object.assign(ancestor.attributes, evidence);
      }
    }
  }

  beginStory(element: XmlNode, kind: string, route?: string | null, attributes: Attributes = {}): { story: StoryState; created: boolean } {
    const locator = this.locator(element), key = `${this.part}\u0000${locator.nodePath.join('/')}`;
    const existing = this.storyKeys.get(key);
    if (existing) return { story: existing, created: false };
    const index = (this.storyCounts.get(kind) ?? 0) + 1;
    this.storyCounts.set(kind, index);
    const value: BuildStory = { id: `story-${kind}-${index}`, kind, route: route || `${wordGroup(kind)}/${index}`,
      part: this.part, rootIds: [], locator, attributes };
    const story = new StoryState(value);
    this.stories.push(value);
    this.storyKeys.set(key, story);
    this.usedParts.add(this.part);
    this.pkg.partMap.get(this.part)!.storyIds.push(value.id);
    if (this.unsupportedMustUnderstand(element)) {
      story.walked = false;
      this.unresolved(element, story, null, this.storyContext(story), 'COMPATIBILITY_UNRESOLVED',
        'Unknown story MustUnderstand namespace; story is retained as evidence.');
    }
    return { story, created: true };
  }

  storyContext(story: StoryState): WalkContext {
    return { style: {}, paragraphStyle: {}, excluded: Boolean(story.value.attributes.excludedFromDefault) };
  }

  endStory(story: StoryState, last: Locator): void {
    if (story.value.kind === 'body' && this.savedPageBreaks === 0) {
      for (const item of this.bodySavedPageObjects) delete item.attributes.savedPage;
    }
    for (const frame of story.fields) {
      this.issue(frame.object, 'FIELD_UNTERMINATED', 'Unterminated field; cached result boundaries are uncertain.');
      frame.object.attributes.resultStatus = 'unknown';
      this.fieldEvidence(frame.object, last, false);
      this.finalizeField(frame.object);
    }
  }

  story(element: XmlNode, kind: string, route?: string | null, attributes?: Attributes): StoryState {
    const { story, created } = this.beginStory(element, kind, route, attributes);
    if (!created) return story;
    if (story.walked) {
      const ctx = this.storyContext(story);
      for (const child of element.children) this.walk(child, story, null, ctx);
    }
    if (story.fields.length) {
      let last = element;
      while (last.children.length) last = last.children[last.children.length - 1]!;
      this.endStory(story, this.locator(last));
    }
    return story;
  }

  walkChildren(element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void {
    for (const child of element.children) this.walk(child, story, parent, ctx);
  }

  selectBranch(element: XmlNode): XmlNode | null {
    const known = this.branchChoices.get(element);
    if (known !== undefined) return known;
    let selected: XmlNode | null = null, reason = 'unsupported-choice';
    for (const child of element.children) {
      if (child.ns !== MARKUP_COMPATIBILITY || child.local !== 'Choice') continue;
      const required = wordTokens(attr(child, 'Requires'));
      if (required.length && required.every(prefix => {
        const ns = child.scope.get(prefix) ?? '';
        return SUPPORTED_NAMESPACES.has(ns) || (ns === WORD_CANVAS && someNode(child,
          node => node.ns === WORD_CANVAS && node.local === 'wpc'));
      })) {
        selected = child;
        reason = 'supported-requires';
        break;
      }
    }
    if (!selected) {
      selected = element.children.find(child => child.ns === MARKUP_COMPATIBILITY && child.local === 'Fallback') ?? null;
      if (selected) reason = 'fallback';
    }
    if (this.retainStoryEvidence) {
      const record: Attributes = { locator: this.locator(element), selection: reason,
        alternatives: element.children.map(child => ({ locator: this.locator(child), requires: attr(child, 'Requires') ?? null,
          disposition: child === selected ? 'selected' : 'alternative-evidence' })) };
      if (selected) record.selectedLocator = this.locator(selected);
      this.branches.push(record);
    }
    this.branchChoices.set(element, selected);
    return selected;
  }

  drawing(element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext, code: string | null = 'DRAWING_CONTENT_UNSUPPORTED',
    message = 'Independent drawing shapes, connectors, chart/diagram content or unresolved compatibility content have no reading representation; supported pictures and textbox text are retained separately.'): BuildObject {
    const object = this.object(element, 'drawing', story, parent, { tag: clarkName(element),
      disposition: ctx.excluded ? 'excluded' : 'unresolved', excludedFromDefault: ctx.excluded }, true);
    if (code) this.issue(object, code, message);
    return object;
  }

  unresolved(element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext, code = 'WORD_CONTENT_UNSUPPORTED',
    message = 'Unsupported Word content subtree is retained as source evidence.'): BuildObject {
    const object = this.object(element, 'unresolved', story, parent, { tag: clarkName(element),
      disposition: ctx.excluded ? 'excluded' : 'unresolved', excludedFromDefault: ctx.excluded }, true);
    this.issue(object, code, message);
    return object;
  }

  propertyContent(element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void {
    for (const subtree of element.children) {
      if (contentBearing(subtree, undefined)) {
        this.unresolved(subtree, story, parent, ctx, 'PROPERTY_CONTENT_UNSUPPORTED',
          'Unexpected content-bearing subtree within Word properties is preserved; it was not flattened as ordinary text.');
      }
    }
  }

  targetInfo(element: XmlNode): Attributes {
    const id = attr(element, 'id') || attr(element, 'embed') || attr(element, 'link') || attr(element, 'dm');
    const relation = id === undefined ? undefined : this.pkg.relationships.get(this.part)?.get(id);
    if (!relation) return { relationshipId: id ?? null, relationshipStatus: 'missing' };
    return { relationshipId: id, target: relation.part ?? relation.target, external: relation.external,
      relationshipType: relation.type, relationshipStatus: 'resolved' };
  }

  fieldParent(story: StoryState, parent: BuildObject | null): BuildObject | null {
    const stack = story.fields;
    if (!stack.length) return parent;
    const field = stack[stack.length - 1]!.container;
    for (let ancestor: BuildObject | null | undefined = parent; ancestor;
      ancestor = ancestor.parentId === null ? undefined : this.byId.get(ancestor.parentId)) {
      if (ancestor.sourceId === field.sourceId) return parent;
    }
    return field;
  }

  private fieldParagraph(element: XmlNode, story: StoryState, paragraph: BuildObject): void {
    let parent = paragraph;
    for (const frame of story.fields) {
      const field = frame.object;
      const fragment = this.object(element, 'field-fragment', story, parent, { fieldId: field.sourceId,
        paragraphId: paragraph.sourceId, paragraphLocator: this.locator(element),
        excludedFromDefault: Boolean(paragraph.attributes.excludedFromDefault || field.attributes.excludedFromDefault) },
      false, field.sourceId);
      append(field.attributes, 'continuationSourceIds', fragment.sourceId);
      field.attributes.paragraphBoundaryStatus ??= 'source-paragraphs';
      if (paragraph.parentId !== frame.scopeId && field.attributes.paragraphBoundaryStatus !== 'partial') {
        field.attributes.paragraphBoundaryStatus = 'partial';
        this.issue(field, 'FIELD_PARAGRAPH_SCOPE_UNRESOLVED',
          'Field crosses a cell or source container boundary; physical paragraphs are retained, but their layout relationship is unresolved.');
      }
      frame.container = parent = fragment;
    }
  }

  private fieldEvidence(object: BuildObject, end: Locator, complete = true): void {
    Object.assign(object.attributes, { sourceXmlKind: 'reserialized-field-span',
      sourceXmlCompleteness: complete ? 'full-span' : 'unterminated-span', sourceSpan: { start: object.locator, end } });
  }

  private finalizeField(object: BuildObject): void {
    const attributes = object.attributes, instruction = attributes.instruction as string;
    Object.assign(attributes, classifyField(instruction));
    if (attributes.fieldInstructionContext || attributes.excludedFromDefault) {
      attributes.disposition = 'excluded';
      return;
    }
    if (attributes.fieldType === 'HYPERLINK' && this.hasLiteralInstruction(attributes)) {
      const hyperlink = staticWordHyperlink(instruction);
      if (hyperlink) Object.assign(attributes, hyperlink);
    }
    if (attributes.resultStatus === 'saved') return;
    if (attributes.formField && typeof attributes.formField === 'object') {
      const ff = attributes.formField as { kind?: string; selectedText?: unknown };
      if (ff.kind === 'checkbox' || (ff.kind === 'dropdown' && typeof ff.selectedText === 'string')) {
        attributes.resultStatus = 'form-field';
        attributes.disposition = 'represented';
        return;
      }
    }
    const nested = (attributes.nestedFieldSourceIds as unknown[] | undefined)?.length;
    if (attributes.resultStatus === 'missing' && (attributes.sourceXmlCompleteness === 'full-span' || attributes.sourceXmlCompleteness === 'full-subtree')
      && /^[ \t\r\n]*QUOTE[ \t\r\n]*$/i.test(instruction) && !nested
      && !(attributes.uninterpretedInstructionSourceIds as unknown[] | undefined)?.length) {
      Object.assign(attributes, { disposition: 'metadata', excludedFromDefault: true, emptyDisplay: true });
      return;
    }
    attributes.disposition = 'unresolved';
    if (attributes.fieldClass !== 'math') {
      this.issue(object, 'FIELD_RESULT_MISSING', 'Field has no usable cached result; instructions were not executed.');
      return;
    }
    const assembled = this.eqInstruction(object);
    const structureUnresolved = attributes.resultStatus !== 'missing' || Boolean(nested)
      || Boolean((attributes.uninterpretedInstructionSourceIds as unknown[] | undefined)?.length);
    attributes.eqConversion = null;
    const source = this.representation(object, visibleControls(stripWordSpace(instruction)));
    Object.assign(source, { role: 'diagnostic', origin: 'source-copy', provenance: { backend: 'word-eq-source-instruction', activation: 'none' } });
    const latex = this.representation(object);
    const issue = this.issue(object, 'EQ_FIELD_PARTIAL',
      'EQ mathematical content has no complete admitted interpretation; the source instruction is retained only as diagnostic evidence.', { fallback: false });
    this.eqJobs.push({ object, ...assembled, structureUnresolved, source, latex, issue });
  }

  private hasLiteralInstruction(attributes: Attributes) {
    if (attributes.sourceXmlCompleteness === 'full-subtree') return true;
    if (attributes.sourceXmlCompleteness !== 'full-span' || attributes.paragraphBoundaryStatus === 'partial'
      || (attributes.uninterpretedInstructionSourceIds as unknown[] | undefined)?.length) return false;
    const runs = attributes.instructionRuns as Attributes[] | undefined;
    return runs?.every(run => {
      const part = this.byId.get(run.sourceId as string)?.attributes;
      const revision = part?.revision as Attributes | undefined;
      const style = part?.style as WordStyle | undefined;
      return part?.nodeKind === 'instrText' && revision?.kind !== 'del' && revision?.kind !== 'moveFrom'
        && !style?.hidden && !style?.webHidden && !style?.specVanish;
    });
  }

  private eqInstruction(object: BuildObject): { instruction: string; runs: Attributes[] | null } {
    const attributes = object.attributes, instruction = attributes.instruction as string;
    const runs = attributes.instructionRuns as Attributes[] | undefined;
    if (!runs?.some(run => run.kind === 'symbol')) return { instruction, runs: runs?.length ? runs : null };
    const scalars = /[\ud800-\udfff]/.test(instruction) ? Array.from(instruction) : undefined;
    const derived: Attributes[] = [], mappings: Attributes[] = [], decoded = new Set<unknown>(), uninterpreted: unknown[] = [];
    let assembled = '', offset = 0;
    for (const run of runs) {
      let text: string, length: number;
      if (run.kind === 'symbol') {
        const source = this.byId.get(run.sourceId as string)!.attributes;
        const [value, evidence] = decodeWordFontSymbol(source.font, explicitWordSymbolCode(source.char), source.style as WordStyle,
          this.context.embeddedFonts);
        if (canonicalSymbolFont(source.font) !== 'symbol' || value === undefined || Array.from(value).length !== 1 || isPua(value)) {
          text = EQ_SYMBOL_PLACEHOLDER;
          uninterpreted.push(run.sourceId);
        } else {
          text = '\\(),;'.includes(value) ? `\\${value}` : value;
          mappings.push({ sourceId: run.sourceId, text: value, eqLiteral: text, provenance: wordSymbolSource(evidence, object) });
          decoded.add(run.sourceId);
        }
        length = Array.from(text).length;
      } else {
        const start = run.start as number, end = run.end as number;
        text = scalars ? scalars.slice(start, end).join('') : instruction.slice(start, end);
        length = end - start;
      }
      assembled += text;
      derived.push({ start: offset, end: offset + length, sourceId: run.sourceId, style: run.style });
      offset += length;
    }
    Object.assign(attributes, { eqInstruction: assembled, eqInstructionRuns: derived, instructionSymbolMappings: mappings });
    const recorded = new Set([...(attributes.uninterpretedInstructionSourceIds as unknown[] | undefined) ?? [], ...uninterpreted]);
    attributes.uninterpretedInstructionSourceIds = [...recorded].filter(id => !decoded.has(id));
    return { instruction: assembled, runs: derived };
  }

  private fieldChar(element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void {
    const stack = story.fields, action = attr(element, 'fldCharType');
    if (action === 'begin') {
      if (stack.length >= 64) wordFailures.tooLarge('Word field nesting budget exceeded.');
      const formField = extractLegacyFormField(element);
      const object = this.object(element, 'field', story, this.fieldParent(story, parent), { instruction: '', resultStatus: 'missing',
        dirty: attr(element, 'dirty') ?? null, locked: attr(element, 'fldLock') ?? null, executed: false, excludedFromDefault: ctx.excluded,
        ...(formField ? { formField } : {}) }, true);
      if (stack.length) append(stack[stack.length - 1]!.object.attributes, 'nestedFieldSourceIds', object.sourceId);
      let paragraph: BuildObject | null | undefined = parent;
      while (paragraph && paragraph.kind !== 'paragraph') paragraph = paragraph.parentId === null ? undefined : this.byId.get(paragraph.parentId);
      object.attributes.paragraphId = paragraph ? paragraph.sourceId : null;
      stack.push({ object, container: object, result: false, scopeId: paragraph ? paragraph.parentId : null, length: 0 });
    } else if ((action === 'separate' || action === 'end') && stack.length) {
      const frame = stack[stack.length - 1]!, locator = this.locator(element);
      this.anchorFieldFragments(frame.container, locator, 'first-field-delimiter',
        { delimiterKind: action, delimiterFieldId: frame.object.sourceId });
      append(frame.object.attributes, 'markers', locator);
      if (action === 'separate') frame.result = true;
      else {
        stack.pop();
        this.fieldEvidence(frame.object, locator);
        this.finalizeField(frame.object);
      }
    } else this.unresolved(element, story, parent, ctx, 'FIELD_BOUNDARY_INVALID', 'Field delimiter has no matching field begin.');
  }

  private section(element: XmlNode, story: StoryState): void {
    if (!this.retainStoryEvidence) return;
    const sections = (story.value.attributes.sections ??= []) as Attributes[];
    const references: Attributes[] = [];
    for (const child of element.children) {
      if (isWord(child) && (child.local === 'headerReference' || child.local === 'footerReference')) {
        references.push({ kind: child.local.replace('Reference', ''), type: attr(child, 'type') ?? 'default', ...this.targetInfo(child) });
      }
    }
    sections.push({ index: sections.length + 1, locator: this.locator(element), references });
  }

  textboxAnchor(
    element: XmlNode,
    story: StoryState,
    parent: BuildObject | null,
    ctx: WalkContext,
    chain?: { id: string; seq: number },
  ): BuildObject {
    return this.unsupportedMustUnderstand(element)
      ? this.unresolved(element, story, parent, ctx, 'COMPATIBILITY_UNRESOLVED', 'Unknown MustUnderstand namespace; subtree interpretation is unresolved.')
      : this.textbox(element, story, parent, ctx, chain);
  }

  linkedTextboxAnchor(
    element: XmlNode,
    story: StoryState,
    parent: BuildObject | null,
    ctx: WalkContext,
    chainId: string,
    seq: number,
  ): BuildObject {
    const object = this.object(element, 'textbox', story, this.fieldParent(story, parent), {
      disposition: ctx.excluded ? 'excluded' : 'represented',
      excludedFromDefault: ctx.excluded,
      textboxChainId: chainId,
      textboxChainSeq: seq,
      linkedContinuation: true,
    }, true);
    const { story: nested } = this.beginStory(element, 'textbox', undefined, {
      anchorId: object.sourceId,
      excludedFromDefault: Boolean(object.attributes.excludedFromDefault),
      textboxChainId: chainId,
      textboxChainSeq: seq,
      linkedContinuation: true,
    });
    object.attributes.storyRef = nested.value.id;
    return object;
  }

  private textbox(
    element: XmlNode,
    story: StoryState,
    parent: BuildObject | null,
    ctx: WalkContext,
    chain?: { id: string; seq: number },
  ): BuildObject {
    const chainAttrs = chain ? { textboxChainId: chain.id, textboxChainSeq: chain.seq } : {};
    const object = this.object(element, 'textbox', story, this.fieldParent(story, parent),
      { disposition: ctx.excluded ? 'excluded' : 'represented', excludedFromDefault: ctx.excluded, ...chainAttrs }, true);
    const nested = this.story(element, 'textbox', undefined,
      { anchorId: object.sourceId, excludedFromDefault: Boolean(object.attributes.excludedFromDefault), ...chainAttrs });
    object.attributes.storyRef = nested.value.id;
    return object;
  }

  private table(element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void {
    const grid = wordChild(element, 'tblGrid');
    const rows: Attributes[] = [];
    const table = this.object(element, 'table', story, parent,
      { gridWidths: grid ? grid.children.map(column => integer(attr(column, 'w'))) : [], rows, coordinateBase: 1 }, true);
    const properties = wordChild(element, 'tblPr');
    for (const node of [properties, grid]) if (node) this.propertyContent(node, story, table, ctx);
    const style = wordChild(properties, 'tblStyle'), conditional = style !== undefined;
    const indent = wordChild(properties, 'tblInd');
    if (!parent && !style && attr(wordChild(properties, 'tblLayout'), 'type') === 'fixed'
      && attr(indent, 'type') === 'dxa' && !wordChild(properties, 'tblpPr') && !wordChild(properties, 'bidiVisual')
      && !wordChild(properties, 'tblCellSpacing') && ['start', 'left'].includes(attr(wordChild(properties, 'jc'), 'val') ?? 'left')) {
      const start = integer(attr(indent, 'w'));
      if (typeof start === 'number' && start >= 0) table.attributes.fixedStartTwips = start;
    }
    if (style) {
      table.attributes.tableStyleId = attr(style, 'val') ?? null;
      this.issue(table, 'CONDITIONAL_TABLE_STYLE_UNRESOLVED', 'Conditional table styles are not resolved for character interpretation.');
    }
    const cellContext: WalkContext = { ...ctx, conditionalTableStyle: conditional };
    let active = new Map<string, BuildObject>(), rowIndex = 0;
    for (const row of element.children) {
      if (!isWord(row, 'tr')) continue;
      rowIndex++;
      const rowProperties = wordChild(row, 'trPr');
      if (rowProperties) this.propertyContent(rowProperties, story, table, ctx);
      const before = integer(attr(wordChild(rowProperties, 'gridBefore'), 'val'));
      const after = integer(attr(wordChild(rowProperties, 'gridAfter'), 'val'));
      const headerProperty = wordChild(rowProperties, 'tblHeader');
      const header = headerProperty !== undefined && !['0', 'false', 'off'].includes(attr(headerProperty, 'val') ?? '1');
      const cellIds: string[] = [], record: Attributes = { index: rowIndex, gridBefore: before, gridAfter: after, cellIds, ...(header && { header: true }) };
      rows.push(record);
      if (rowProperties && someNode(rowProperties, node => node.local.endsWith('Change') || node.local === 'ins' || node.local === 'del')) {
        this.issue(table, 'STRUCTURAL_REVISION_UNSUPPORTED', 'Table row/cell structural revisions are not fully applied.');
      }
      let column = before + 1;
      const nextActive = new Map<string, BuildObject>();
      for (const item of row.children) {
        if (!isWord(item, 'tc')) {
          if (isWord(item, 'trPr')) continue;
          if (isWord(item, 'tblPrEx')) {
            record.propertiesLocator = this.locator(item);
            this.propertyContent(item, story, table, ctx);
            continue;
          }
          this.unresolved(item, story, table, ctx, 'TABLE_ROW_CONTENT_UNSUPPORTED', 'Unsupported table row child retained; grid interpretation may be incomplete.');
          continue;
        }
        const cellProperties = wordChild(item, 'tcPr');
        const span = Math.max(1, integer(attr(wordChild(cellProperties, 'gridSpan'), 'val'), 1));
        const vertical = wordChild(cellProperties, 'vMerge'), horizontal = wordChild(cellProperties, 'hMerge');
        const merge = vertical ? attr(vertical, 'val') ?? 'continue' : null;
        const backgroundColor = directWordCellBackground(cellProperties);
        const cell = this.object(item, 'cell', story, table, { tableId: table.sourceId, row: rowIndex, column, rowSpan: 1, columnSpan: span,
          merge, gridBefore: before, gridAfter: after, excludedFromDefault: ctx.excluded, ...(backgroundColor && { backgroundColor }) }, true);
        cellIds.push(cell.sourceId);
        const key = `${column}:${span}`;
        if (merge === 'continue') {
          const anchor = active.get(key);
          if (anchor) {
            cell.attributes.mergeOriginId = anchor.sourceId;
            (anchor.attributes.rowSpan as number)++;
            nextActive.set(key, anchor);
          } else this.issue(cell, 'TABLE_MERGE_ORPHAN', 'Vertical merge continuation has no compatible source anchor.');
        } else if (merge === 'restart') nextActive.set(key, cell);
        if (horizontal) {
          this.issue(cell, 'TABLE_HMERGE_UNSUPPORTED', 'Legacy hMerge is preserved but not converted to an assumed gridSpan.');
          cell.attributes.hMerge = attr(horizontal, 'val') ?? 'continue';
        }
        if (cellProperties?.children.some(node => node.local.endsWith('Change') || node.local === 'cellIns' || node.local === 'cellDel' || node.local === 'cellMerge')) {
          this.issue(cell, 'STRUCTURAL_REVISION_UNSUPPORTED', 'Cell structural revision is preserved but not fully applied.');
        }
        this.walkChildren(item, story, cell, cellContext);
        column += span;
      }
      active = nextActive;
    }
    for (const child of element.children) {
      if (isWord(child) && (child.local === 'tblPr' || child.local === 'tblGrid' || child.local === 'tr')) continue;
      this.unresolved(child, story, table, ctx, 'TABLE_STRUCTURE_UNSUPPORTED', 'Unsupported table structure is preserved; physical row interpretation is partial.');
    }
  }

  private text(element: XmlNode, tag: string, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void {
    if (tag === 'br' && story.value.kind === 'body' && !ctx.excluded && attr(element, 'type') === 'page') {
      this.savedPageBreaks++;
    }
    const text = TEXT_ELEMENTS.get(tag) ?? element.text;
    const stack = story.fields, open = stack.length ? stack[stack.length - 1]! : undefined;
    const instruction = tag === 'instrText' || tag === 'delInstrText' || open !== undefined && !open.result;
    const excluded = ctx.excluded || instruction || tag === 'delText'
      || stack.some(frame => !frame.result || Boolean(frame.object.attributes.excludedFromDefault));
    const attributes: Attributes = { text, style: ctx.style, nodeKind: tag, xmlSpace: attr(element, 'space') ?? null };
    if (!instruction) attributes.disposition = excluded ? 'excluded' : 'represented';
    attributes.excludedFromDefault = excluded;
    attributes.revision = ctx.revision ?? null;
    if (instruction) attributes.fieldInstruction = true;
    const object = this.object(element, 'text', story, this.fieldParent(story, parent), attributes);
    if (instruction && !open) {
      this.issue(object, 'FIELD_INSTRUCTION_ORPHAN', 'Field instruction has no matching complex field; it remains diagnostic source metadata.');
    }
    if (open) {
      attributes.fieldId = open.object.sourceId;
      if (instruction) {
        const field = open.object.attributes, start = open.length;
        field.instruction = field.instruction as string + text;
        open.length += scalarLength(text);
        append(field, 'instructionRuns', { start, end: open.length, sourceId: object.sourceId, style: scriptStyle(ctx.style) });
      }
    }
    if (!excluded) {
      const display = visibleControls(text);
      if (display !== text) this.issue(object, 'CONTROL_CHARACTERS_ESCAPED', 'Source controls are shown with visible escapes.', { fallback: false });
      this.representation(object, display);
    }
  }

  private symbol(element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void {
    const code = qualifiedAttr(element, 'char', WORD_NAMESPACES) ?? '', codePoint = hexInteger(code);
    const font = qualifiedAttr(element, 'font', WORD_NAMESPACES) ?? null;
    const object = this.object(element, 'symbol', story, this.fieldParent(story, parent), { font, char: code,
      codePoint: codePoint ?? null, style: ctx.style, disposition: ctx.excluded ? 'excluded' : 'unresolved', excludedFromDefault: ctx.excluded }, true);
    const stack = story.fields, open = stack.length ? stack[stack.length - 1]! : undefined;
    if (open && !open.result) {
      append(open.object.attributes, 'instructionRuns',
        { kind: 'symbol', start: open.length, end: open.length, sourceId: object.sourceId, style: scriptStyle(ctx.style) });
    }
    if (codePoint === undefined || codePoint > 0x10ffff || codePoint >= 0xd800 && codePoint <= 0xdfff) {
      this.issue(object, 'SYMBOL_CODE_INVALID', 'Source symbol character code is invalid.');
    }
  }

  private resolveOmmlEmbeddedMath(objectNode: XmlNode, cache: WeakMap<XmlNode, WordOmmlEmbeddedMath | null>): WordOmmlEmbeddedMath | undefined {
    const existing = cache.get(objectNode);
    if (existing !== undefined) return existing ?? undefined;
    const result = this.decodeOmmlEmbeddedMath(objectNode);
    cache.set(objectNode, result ?? null);
    return result;
  }

  private decodeOmmlEmbeddedMath(objectNode: XmlNode): WordOmmlEmbeddedMath | undefined {
    if (typeof this.pkg.bytesSync !== 'function') return undefined;
    const oleNodes: XmlNode[] = [], imageNodes: XmlNode[] = [];
    let unexpected = false;
    eachNode(objectNode, node => {
      if (node === objectNode) return;
      if (node.local === 'OLEObject' && DRAWING_NAMESPACES.has(node.ns)) { oleNodes.push(node); return; }
      if (node.local === 'imagedata' && DRAWING_NAMESPACES.has(node.ns)) { imageNodes.push(node); return; }
      if (node.parent?.local === 'OLEObject' && DRAWING_NAMESPACES.has(node.parent.ns)
        && DRAWING_NAMESPACES.has(node.ns) && ['LockedField', 'LinkType', 'FieldCodes'].includes(node.local)) return;
      if (hasNonspace(node.text) || hasNonspace(node.tail) || isWord(node, 'txbxContent')) unexpected = true;
    });
    if (unexpected || oleNodes.length !== 1) return undefined;
    const ole = oleNodes[0]!;
    const oleType = attr(ole, 'Type');
    if (oleType && oleType.toLowerCase() !== 'embed') return undefined;
    const info = this.targetInfo(ole);
    if (info.external) return undefined;
    const progId = attr(ole, 'ProgID') ?? null;
    const part = typeof info.target === 'string' && this.pkg.partMap.has(info.target) ? info.target : undefined;
    const size = part === undefined ? undefined : this.pkg.partMap.get(part)?.bytes;
    let payload: Buffer | undefined, sha256: string | undefined;
    if (part !== undefined && size !== undefined && size <= EMBEDDED_OBJECT_LIMIT) {
      try {
        payload = this.pkg.bytesSync(part);
        sha256 = equationHash(payload);
      } catch (error) {
        if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error;
      }
    }
    const sourceLayer = this.origin === 'normalized' ? 'normalized' : 'original';
    const item = readEmbeddedObject(progId, info.target ?? null, sha256 ? size : undefined, payload, sha256, sourceLayer);
    if (item.isEquation && !item.incomplete && item.formula) {
      if (part) this.usedParts.add(part);
      for (const img of imageNodes) {
        const imgInfo = this.targetInfo(img);
        if (!imgInfo.external && typeof imgInfo.target === 'string' && this.pkg.partMap.has(imgInfo.target)) this.usedParts.add(imgInfo.target);
      }
      return { latex: item.formula, provenance: item.result };
    }
    if (item.isEquation && item.result.code === 'MTEF_SOURCE_UNAVAILABLE' && imageNodes.length === 1) {
      const img = imageNodes[0]!;
      const imgInfo = this.targetInfo(img);
      const imgPart = !imgInfo.external && typeof imgInfo.target === 'string' ? imgInfo.target : undefined;
      const entry = imgPart ? this.pkg.partMap.get(imgPart) : undefined;
      if (imgPart && entry?.bytes && entry.bytes <= MAX_MATH_WMF_BYTES && (/\.wmf$/iu.test(imgPart) || /\/(?:x-)?wmf$/iu.test(entry.contentType ?? ''))) {
        try {
          const math = wmfPictureFormula(this.pkg.bytesSync(imgPart), sourceLayer);
          if (math?.provenance.backend === 'wmf-mtef') {
            this.usedParts.add(imgPart);
            return { latex: math.text, provenance: { ...math.provenance, part: imgPart } };
          }
        } catch (error) {
          if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error;
        }
      }
    }
    return undefined;
  }

  walk(element: XmlNode, story: StoryState, parent: BuildObject | null, ctx: WalkContext): void {
    const namespace = element.ns, tag = element.local;
    if (this.unsupportedMustUnderstand(element)) {
      this.unresolved(element, story, parent, ctx, 'COMPATIBILITY_UNRESOLVED', 'Unknown MustUnderstand namespace; subtree interpretation is unresolved.');
      return;
    }
    if (namespace === MARKUP_COMPATIBILITY && tag === 'AlternateContent') {
      const selected = this.selectBranch(element);
      if (selected) this.walkChildren(selected, story, parent, ctx);
      else this.unresolved(element, story, parent, ctx, 'COMPATIBILITY_UNRESOLVED', 'No supported AlternateContent branch.');
      return;
    }
    if (OMML_NAMESPACES.has(namespace)) {
      if (tag === 'oMathPara') {
        const display: WalkContext = { ...ctx, displayMath: true };
        for (const child of element.children) if (child.local !== 'oMathParaPr') this.walk(child, story, parent, display);
      } else if (tag === 'oMath') {
        let sourceText = '';
        const followingContent: XmlNode[] = [];
        eachNode(element, node => {
          if (node.local === 't' && OMML_NAMESPACES.has(node.ns)) sourceText += node.text;
          if ((node.local !== 'commentReference' && node.local !== 'br') || !isWordOmmlMetadata(node)) return;
          for (let ancestor = node.parent!; ancestor !== element; ancestor = ancestor.parent!) {
            if (!OMML_NAMESPACES.has(ancestor.ns)) return;
          }
          followingContent.push(node);
        });
        const object = this.object(element, 'equation', story, this.fieldParent(story, parent), { display: ctx.displayMath ?? false, sourceText,
          disposition: ctx.excluded ? 'excluded' : 'unresolved', excludedFromDefault: ctx.excluded, style: ctx.style }, true);
        const embeddedCache = new WeakMap<XmlNode, WordOmmlEmbeddedMath | null>();
        this.equationJobs.push({ object, omml: interpretWordOmml(element, this.context, ctx.paragraphStyle,
          node => this.resolveOmmlEmbeddedMath(node, embeddedCache)) });
        for (const node of followingContent) this.walk(node, story, parent, ctx);
      } else this.unresolved(element, story, parent, ctx);
      return;
    }
    if (!WORD_NAMESPACES.has(namespace)) {
      this.unresolved(element, story, parent, ctx);
      return;
    }
    if (tag === 'p') {
      const pBreak = wordChild(wordChild(element, 'pPr'), 'pageBreakBefore');
      if (story.value.kind === 'body' && !ctx.excluded && pBreak && !['0', 'false', 'off'].includes(attr(pBreak, 'val') ?? '1')) {
        this.savedPageBreaks++;
      }
      const [resolved, issues] = this.context.paragraph(element, story.value.id, ctx.conditionalTableStyle);
      const style = this.styles.finalize(resolved), numbering = style.numbering as Attributes | undefined;
      const attributes: Attributes = { style, paraId: attr(element, 'paraId') ?? null, excludedFromDefault: ctx.excluded };
      if (numbering) {
        attributes.numbering = numbering;
        attributes.resolvedMarker = numbering.resolvedMarker ?? null;
        attributes.disposition = ctx.excluded ? 'excluded' : numbering.status === 'resolved' ? 'represented' : 'unresolved';
      }
      const object = this.object(element, 'paragraph', story, parent, attributes, true);
      for (const code of issues) {
        this.issue(object, code, 'Paragraph context is only partially interpreted.', { knownLoss: code.startsWith('NUMBERING_') && !ctx.excluded });
      }
      this.fieldParagraph(element, story, object);
      this.walkChildren(element, story, object, { ...ctx, paragraphStyle: style, style: (style.runStyle as WordStyle | undefined) ?? {} });
      return;
    }
    if (tag === 'tbl') return this.table(element, story, parent, ctx);
    if (tag === 'r') {
      const [resolved, issues] = this.context.run(element, ctx.paragraphStyle);
      const style = this.styles.finalize(resolved);
      const before = this.objects.length;
      this.walkChildren(element, story, parent, { ...ctx, style, excluded: Boolean(ctx.excluded || style.hidden || style.webHidden || style.specVanish) });
      if (issues.length) {
        for (let at = before, end = this.objects.length; at < end; at++) {
          const object = this.objects[at]!;
          if (object.kind !== 'text' && object.kind !== 'symbol' && object.kind !== 'equation') continue;
          for (const code of issues) this.issue(object, code, 'Run font/style context is unresolved.');
        }
      }
      return;
    }
    if (PROPERTY_ELEMENTS.has(tag)) {
      if (this.retainStoryEvidence && tag === 'smartTagPr') {
        this.metadata.push({ locator: this.locator(element), tag: clarkName(element), disposition: 'metadata-evidence' });
      }
      this.propertyContent(element, story, this.fieldParent(story, parent), ctx);
      const section = tag === 'sectPr' ? element : tag === 'pPr' ? wordChild(element, 'sectPr') : undefined;
      if (section) this.section(section, story);
      return;
    }
    if (TEXT_ELEMENTS.has(tag)) return this.text(element, tag, story, parent, ctx);
    if (tag === 'sym') return this.symbol(element, story, parent, ctx);
    if (tag === 'fldChar') return this.fieldChar(element, story, parent, ctx);
    if (tag === 'fldSimple') {
      const object = this.object(element, 'field', story, this.fieldParent(story, parent), { instruction: attr(element, 'instr') ?? '',
        locked: attr(element, 'fldLock') ?? null, dirty: attr(element, 'dirty') ?? null, resultStatus: 'missing', executed: false,
        excludedFromDefault: ctx.excluded, sourceXmlCompleteness: 'full-subtree' }, true);
      for (let ancestor = object.parentId === null ? undefined : this.byId.get(object.parentId); ancestor;
        ancestor = ancestor.parentId === null ? undefined : this.byId.get(ancestor.parentId)) {
        const owner = ancestor.kind === 'field-fragment' ? this.byId.get(ancestor.attributes.fieldId as string) : ancestor;
        if (owner?.kind === 'field') {
          append(owner.attributes, 'nestedFieldSourceIds', object.sourceId);
          break;
        }
      }
      const before = this.objects.length;
      this.walkChildren(element, story, object, ctx);
      for (let at = before; at < this.objects.length; at++) {
        const item = this.objects[at]!;
        if (FIELD_RESULT.has(item.kind) && !item.attributes.fieldInstructionContext && !item.attributes.fieldInstruction) {
          object.attributes.resultStatus = 'saved';
          break;
        }
      }
      this.finalizeField(object);
      return;
    }
    if (tag === 'ins' || tag === 'del' || tag === 'moveFrom' || tag === 'moveTo') {
      const revision = { kind: tag, id: attr(element, 'id') ?? null, author: attr(element, 'author') ?? null, date: attr(element, 'date') ?? null };
      this.walkChildren(element, story, parent, { ...ctx, excluded: ctx.excluded || tag === 'del' || tag === 'moveFrom', revision });
      return;
    }
    if (tag === 'hyperlink') {
      const object = this.object(element, 'link', story, this.fieldParent(story, parent), { ...this.targetInfo(element),
        anchor: attr(element, 'anchor') ?? null, history: attr(element, 'history') ?? null, excludedFromDefault: ctx.excluded }, true);
      this.walkChildren(element, story, object, ctx);
      return;
    }
    if (tag === 'footnoteReference' || tag === 'endnoteReference' || tag === 'commentReference') {
      const kind = tag.replace('Reference', ''), id = attr(element, 'id');
      const object = this.object(element, 'note', story, this.fieldParent(story, parent), { noteKind: kind, noteId: id ?? null,
        disposition: ctx.excluded ? 'excluded' : 'represented', excludedFromDefault: ctx.excluded });
      this.representation(object, `[${kind} ${id ?? '?'}]`);
      this.notes.push(object);
      return;
    }
    if (tag === 'txbxContent') {
      this.textbox(element, story, parent, ctx);
      return;
    }
    if (tag === 'drawing' || tag === 'pict' || tag === 'object') return this.drawings.drawing(this, element, story, parent, ctx);
    if (tag === 'sdt') {
      const properties = wordChild(element, 'sdtPr'), content = wordChild(element, 'sdtContent');
      const control = extractSdtControl(properties);
      const object = this.object(element, 'content-control', story, parent, {
        propertiesLocator: properties ? this.locator(properties) : null,
        ...(control ? { control } : {}),
      }, true);
      if (content) this.walkChildren(content, story, object, ctx);
      else if (control?.kind === 'checkbox' || (control?.kind === 'date' && typeof control.fullDate === 'string')) {
        object.attributes.disposition = 'represented';
      } else {
        object.attributes.disposition = 'unresolved';
        this.issue(object, 'CONTENT_CONTROL_EMPTY', 'Content control has no supported content subtree.');
      }
      return;
    }
    if (TRANSPARENT_ELEMENTS.has(tag)) return this.walkChildren(element, story, parent, ctx);
    if (MARKER_ELEMENTS.has(tag)) {
      if (tag === 'lastRenderedPageBreak' && story.value.kind === 'body' && !ctx.excluded) {
        this.savedPageBreaks++;
      }
      if (this.retainStoryEvidence && tag === 'bookmarkStart') {
        ((story.value.attributes.bookmarks ??= []) as Attributes[]).push({ name: attr(element, 'name') ?? null, id: attr(element, 'id') ?? null,
          locator: this.locator(element), ...(ctx.excluded && { excluded: true }),
          ...(parent?.kind === 'paragraph' && { paragraphId: parent.sourceId }) });
      }
      return;
    }
    if ((tag === 'separator' || tag === 'continuationSeparator') && story.value.attributes.excludedFromDefault) return;
    if (tag === 'altChunk') {
      const info = this.targetInfo(element);
      const object = this.unresolved(element, story, parent, ctx, 'ALTCHUNK_UNSUPPORTED', 'Imported altChunk content was inventoried but not executed or interpreted.');
      Object.assign(object.attributes, info);
      if (!info.external && typeof info.target === 'string' && this.pkg.partMap.has(info.target)) {
        object.attributes.altChunkPart = info.target;
      }
      return;
    }
    this.unresolved(element, story, parent, ctx);
  }
}

export function append(attributes: Attributes, key: string, item: unknown): void {
  const list = attributes[key] as unknown[] | undefined;
  if (list) list.push(item);
  else attributes[key] = [item];
}

function scalarLength(text: string): number {
  let length = text.length;
  for (let at = 0; at < text.length - 1; at++) {
    const unit = text.charCodeAt(at);
    if (unit >= 0xd800 && unit <= 0xdbff && (text.charCodeAt(at + 1) & 0xfc00) === 0xdc00) {
      length--;
      at++;
    }
  }
  return length;
}

function scriptStyle(style: WordStyle): WordStyle {
  const result: WordStyle = {};
  for (const key in style) if (key === 'vertAlign' || key === 'position') result[key] = style[key];
  return result;
}

function hexInteger(code: string): number | undefined {
  const text = stripWordSpace(code).replace(/^([+-]?)0[xX]/, '$1');
  if (!/^[+-]?[0-9a-fA-F]+(?:_[0-9a-fA-F]+)*$/.test(text)) return undefined;
  const value = Number.parseInt(text.replace(/_/g, ''), 16);
  return Number.isSafeInteger(value) ? value : undefined;
}

export function contentBearing(node: XmlNode, parent?: XmlNode): boolean {
  const word = isWord(node);
  if (word && CONTENT_ELEMENTS.has(node.local) && !(node.local === 'tab' && isWord(parent, 'tabs'))
    || node.local === 'oMath' && OMML_NAMESPACES.has(node.ns) || hasNonspace(node.text)) return true;
  for (const child of node.children) if (contentBearing(child, node)) return true;
  return false;
}
