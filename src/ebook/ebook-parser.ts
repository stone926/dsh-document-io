import { ebookOrnament, EbookVisuals, smallInlineGraphic } from './ebook-visual.js';
import { createHash } from 'node:crypto';
import { readFile, stat } from 'node:fs/promises';
import type { EpubMediaCatalog } from './ebook-media.js';
import type { EbookPacking } from './ebook-packing.js';
import { uniformFormulaWeight } from '../office/formula-weight.js';
import { readMathML } from './ebook-mathml.js';
import { ebookLayout } from './ebook-layout.js';
import { EbookArchive } from './ebook-archive.js';
import { ebookCssUrls } from './ebook-css-resources.js';
import { parseEpub, type LoadPackage, type StylesheetLookupResult } from './ebook-epub.js';
import { requireEpubArchivePath, tryResolveEpubArchivePath } from './ebook-paths.js';
import { xhtmlForHtml } from './ebook-xml.js';
import { EbookStyles, EbookStylesheetCache, inlineScript, isSmallerInlineStyle, styleHeading, styleIndented, uniformInlineHeading, type EbookStyle, type EbookStylesheet } from './ebook-styles.js';
import { kindleFontLookup, projectEbookCharacters, type EbookCharacterRecord } from './ebook-character-recovery.js';
import {
  EBOOK_ATOMIC_LINE_LIMIT, EBOOK_CONTINUATION_MARKER, ebookMarker, ebookNestedMarker, ebookParagraph, ebookTableCell, ebookVisualMarker, escapeEbookInline, wrapEbookPieces, wrapEbookReading, wrapMarker,
  type EbookCellPiece, type EbookReadingPiece, type PicturePosition,
} from './ebook-reading.js';
import type { RubyLineSpan } from '../resource-types.js';
import { parse, serializeOuter, type DefaultTreeAdapterMap } from 'parse5';
import { parseMobi, type MobiSectionOptions } from './ebook-mobi.js';
import { DEFAULT_CONFIG, positiveConfigValue } from '../config.js';
import type { DocumentConfig } from '../service-types.js';
import type { TableIR, TableCell } from '../grid-types.js';
import { DocumentError } from '../errors.js';
import { ebookWarningHasKnownLoss } from './ebook-warning-policy.js';
import { isEbook } from '../document-formats.js';
export { detectEbookFormat } from './ebook-format.js';
export { xhtmlForHtml } from './ebook-xml.js';
type Node = DefaultTreeAdapterMap['node'];
type Element = DefaultTreeAdapterMap['element'];
export interface EbookLocation { section: number; href: string; coordinateSpace: 'ebook-spine' | 'ebook-linked-resource' }
export interface EbookBlock { blockId: string; label: string; text: string; locations: EbookLocation[] }
export interface EbookPosition { kind: 'before' | 'after' | 'section' | 'omitted'; blockId?: string }
export interface EbookTarget { kind: 'internal' | 'external' | 'unresolved'; section?: number; href?: string; blockId?: string; position?: EbookPosition; reason?: string }
export interface EbookRuby { source: string; base: string; readings: string[]; groups: { base: string; readings: string[] }[]; blockId?: string }
export interface EbookStyledContent { sourceId: number; tag: string; attributes: Record<string, string>; styleId: number; blockId?: string; position?: EbookPosition }
export interface EbookSectionIssues { issueCodes?: string[]; omittedElements?: Record<string, number> }
export interface EbookHiddenBlock { reason: 'html-hidden' | 'display-none' | 'visibility-hidden'; tag: string; text: string }
export interface EbookSection extends EbookSectionIssues { sourceHtml?: string; xhtml?: true; characterRecovery?: EbookCharacterRecord[]; sourcePositions?: { offset: number; blockId?: string; position?: EbookPosition }[]; spineOrdinal?: number; supplemental?: true; nonlinear?: true; hiddenBlocks?: EbookHiddenBlock[]; linkedFrom?: { href: string; reference: string }; stylesheets?: EbookStylesheet[]; styles?: EbookStyle[]; styledContent?: EbookStyledContent[]; ruby?: EbookRuby[]; id: string; href: string; title: string; order: number; blocks: string[]; anchors: { id: string; tag: string; blockId?: string; position?: EbookPosition }[]; links: { href: string; text: string; note?: true; blockId?: string; position?: EbookPosition; target?: EbookTarget }[]; formulas: { source: string; text: string }[] }
export type EbookTable = TableIR & { nestedTables?: { self_ref: string; row: number; column: number }[]; parentTable?: { self_ref: string; row: number; column: number } };
export type EbookTableCell = TableCell;
export interface EbookDocument {
  media?: EpubMediaCatalog['items'];
  navigation?: EbookNavigationEntry[]; metadata: Record<string, unknown>; sections: EbookSection[];
  linkTargets?: Record<string, { href?: string; attribute?: string; value?: string; sourceOffset?: number; reason?: string }>;
  texts: EbookBlock[]; tables: EbookTable[]; pictures: Record<string, unknown>[];
}
export interface EbookNavigationEntry { href: string; text: string; depth: number; sourceHref: string; target?: EbookTarget }
export interface EbookParseResult {
  document: EbookDocument; view: string;
  index: { totalLines: number; picturePositions?: PicturePosition[]; blocks: { blockId: string; label: string; startLine: number; endLine: number; locations: EbookLocation[] }[]; rubyLines?: Record<number, RubyLineSpan[]> };
  warnings: string[]; coverage: Record<string, unknown>;
}
function fail(message: string): never { throw new DocumentError('DOCUMENT_CORRUPT', message, { backend: 'node-ebook' }); }
function budget(message: string): never { throw new DocumentError('DOCUMENT_TOO_LARGE', message, { backend: 'node-ebook' }); }
function limits(config: DocumentConfig) {
  const artifacts = positiveConfigValue(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes);
  const expanded = positiveConfigValue(config.maxUncompressedBytes, DEFAULT_CONFIG.maxUncompressedBytes);
  return {
    entries: positiveConfigValue(config.maxArchiveEntries, DEFAULT_CONFIG.maxArchiveEntries),
    expanded,
    xml: expanded,
    depth: positiveConfigValue(config.maxNestingDepth, DEFAULT_CONFIG.maxNestingDepth),
    objects: Number.MAX_SAFE_INTEGER,
    cells: positiveConfigValue(config.maxRangeCells, DEFAULT_CONFIG.maxRangeCells),
    text: artifacts,
    view: artifacts,
    lines: Number.MAX_SAFE_INTEGER,
    width: positiveConfigValue(config.readMaxLineLength, DEFAULT_CONFIG.readMaxLineLength),
  };
}
type Limits = ReturnType<typeof limits>;
const unsafeControls = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069\ufffe\uffff]/u;
const removeUnsafeControls = new RegExp(unsafeControls, 'gu');
function clean(text: string) { return text.replace(removeUnsafeControls, '').replace(/\r\n?/g, '\n'); }
function normalized(text: string) { return clean(text).replace(/\s+/gu, ' ').trim(); }
const archivePath = (base: string, href: string) => requireEpubArchivePath(base, href);
interface EbookTargetIndex {
  sectionCount: number;
  byHref: Map<string, EbookSection>;
  anchorsBySection: WeakMap<EbookSection, { count: number; byId: Map<string, EbookSection['anchors'][number]> }>;
  positionsBySection: WeakMap<EbookSection, { count: number; byOffset: Map<number, NonNullable<EbookSection['sourcePositions']>[number]> }>;
}

const ebookTargetIndices = new WeakMap<EbookDocument, EbookTargetIndex>();

function targetIndexFor(document: EbookDocument): EbookTargetIndex {
  const existing = ebookTargetIndices.get(document);
  if (existing && existing.sectionCount === document.sections.length) return existing;
  const byHref = new Map<string, EbookSection>();
  for (const section of document.sections) {
    if (!byHref.has(section.href)) byHref.set(section.href, section);
  }
  const index: EbookTargetIndex = {
    sectionCount: document.sections.length,
    byHref,
    anchorsBySection: new WeakMap(),
    positionsBySection: new WeakMap(),
  };
  ebookTargetIndices.set(document, index);
  return index;
}

function sectionAnchor(index: EbookTargetIndex, section: EbookSection, id: string): EbookSection['anchors'][number] | undefined {
  let cached = index.anchorsBySection.get(section);
  if (!cached || cached.count !== section.anchors.length) {
    const byId = new Map<string, EbookSection['anchors'][number]>();
    for (const anchor of section.anchors) {
      if (!byId.has(anchor.id)) byId.set(anchor.id, anchor);
    }
    cached = { count: section.anchors.length, byId };
    index.anchorsBySection.set(section, cached);
  }
  return cached.byId.get(id);
}

function sectionPosition(
  index: EbookTargetIndex,
  section: EbookSection,
  offset: number,
): NonNullable<EbookSection['sourcePositions']>[number] | undefined {
  const positions = section.sourcePositions;
  if (!positions?.length) return undefined;
  let cached = index.positionsBySection.get(section);
  if (!cached || cached.count !== positions.length) {
    const byOffset = new Map<number, NonNullable<EbookSection['sourcePositions']>[number]>();
    for (const pos of positions) {
      if (!byOffset.has(pos.offset)) byOffset.set(pos.offset, pos);
    }
    cached = { count: positions.length, byOffset };
    index.positionsBySection.set(section, cached);
  }
  return cached.byOffset.get(offset);
}

export function resolveEbookTarget(document: EbookDocument, from: string, reference: string): EbookTarget {
  const index = targetIndexFor(document);
  if (/^(?:kindle|filepos):/i.test(reference)) {
    const mapped = document.linkTargets?.[reference];
    if (mapped?.href && mapped.sourceOffset !== undefined) {
      const section = index.byHref.get(mapped.href);
      const position = section ? sectionPosition(index, section, mapped.sourceOffset) : undefined;
      if (!section || !position || !position.blockId && !position.position) return { kind: 'unresolved', href: reference, reason: 'MOBI file position has no represented source node or reading boundary.' };
      return { kind: 'internal', section: section.order, href: section.href, ...(position.blockId ? { blockId: position.blockId } : {}), ...(position.position ? { position: position.position } : {}) };
    }
    if (!mapped?.href || !mapped.attribute || mapped.value === undefined) return { kind: 'unresolved', href: reference, reason: mapped?.reason ?? 'Source-internal Kindle position has no verified target mapping.' };
    const section = index.byHref.get(mapped.href);
    const content = section?.styledContent?.find(item => item.attributes[mapped.attribute!] === mapped.value);
    const anchorId = ['id', 'name'].includes(mapped.attribute) ? mapped.value : content?.attributes.id || (content?.tag === 'a' ? content.attributes.name : undefined);
    const anchor = anchorId && section ? sectionAnchor(index, section, anchorId) : undefined;
    const blockId = content?.blockId ?? anchor?.blockId;
    const position = content?.position ?? anchor?.position;
    if (!section || !content || !blockId && !position) return { kind: 'unresolved', href: reference, reason: 'Verified Kindle selector has no represented reading target.' };
    return { kind: 'internal', section: section.order, href: section.href, ...(blockId ? { blockId } : {}), ...(position ? { position } : {}) };
  }
  if (/^[a-z][a-z\d+.-]*:/i.test(reference) || reference.startsWith('//')) return { kind: 'external', href: reference };
  let href: string, fragment: string;
  try {
    const separator = reference.indexOf('#'), path = (separator < 0 ? reference : reference.slice(0, separator)).split('?')[0]!;
    href = path ? archivePath(from, path) : from;
    fragment = separator < 0 ? '' : decodeURIComponent(reference.slice(separator + 1));
  } catch { return { kind: 'unresolved', href: reference, reason: 'Invalid internal resource reference.' }; }
  const section = index.byHref.get(href);
  if (!section) return { kind: 'unresolved', href, reason: 'Target is outside the loaded spine/text sections and linked manifest HTML resources.' };
  if (!fragment) return { kind: 'internal', section: section.order, href, ...(section.blocks[0] ? { blockId: section.blocks[0] } : { position: { kind: 'section' } }) };
  const anchor = sectionAnchor(index, section, fragment);
  if (!anchor) return { kind: 'unresolved', href: `${href}#${fragment}`, reason: 'Fragment is absent from the target section.' };
  return { kind: 'internal', section: section.order, href: `${href}#${fragment}`, ...(anchor.blockId ? { blockId: anchor.blockId } : {}), ...(anchor.position ? { position: anchor.position } : {}) };
}
interface SectionOptions extends Omit<MobiSectionOptions, 'stylesheet'> {
  stylesheet?: (href: string, baseHref?: string) => StylesheetLookupResult;
  xhtml?: boolean;
  spineOrdinal?: number;
  supplemental?: true;
  nonlinear?: true;
  linkedFrom?: { href: string; reference: string };
}

// MOBI writers can finish with a page break followed by empty, unaddressed
// anchors and closing tags. Keep the source segment and its original ordinal.
function emptyMobiTrailer(nodes: readonly Node[], options: SectionOptions) {
  return options.afterLastPageBreak && !options.sourceOffsets?.length && nodes.every(node =>
    node.nodeName === '#document' || ('value' in node && !node.value.trim())
    || (element(node) && !node.attrs.length && ['html', 'head', 'body', 'a'].includes(node.tagName)));
}

function element(node: Node): node is Element { return 'tagName' in node; }
function attr(node: Element, name: string) { return node.attrs.find(item => item.name === name)?.value ?? ''; }
function nodeChildren(node: Node): Node[] { return 'childNodes' in node ? node.childNodes : []; }
const ignored = new Set(['head', 'script', 'style', 'template', 'iframe', 'object', 'embed']);
function annotation(node: Node): boolean {
  if (!element(node)) return false;
  const semantic = `${attr(node, 'epub:type')} ${attr(node, 'role')}`;
  if (/(?:^|\s)(?:footnote|endnote|rearnote|annotation|doc-footnote|doc-endnote)(?:\s|$)/.test(semantic)) return true;
  if (node.tagName !== 'span') return false;
  for (const child of nodeChildren(node)) {
    if ('value' in child && child.nodeName === '#text' && !child.value.trim()) continue;
    if (!element(child) || !['img', 'image'].includes(child.tagName)) break;
    if (/(?:側批|侧批|夾批|夹批|眉批|回前批|回後批|回后批)/u.test(attr(child, 'alt'))) return true;
  }
  return false;
}
const attributeToken = (node: Element, name: string, token: string) => attr(node, name).split(/\s+/u).includes(token);
function visualReferences(node: Element): string[] {
  const direct = attr(node, 'src') || attr(node, 'href') || attr(node, 'xlink:href') || attr(node, 'recindex');
  const result = direct ? [direct] : [];
  if (node.tagName === 'audio' || node.tagName === 'video') {
    for (const child of nodeChildren(node)) if (element(child) && child.tagName === 'source') {
      const source = attr(child, 'src'); if (source) result.push(source);
    }
  }
  if (node.tagName === 'svg') {
    const pending = [...nodeChildren(node)].reverse();
    while (pending.length) { const child = pending.pop()!; if (element(child) && child.tagName === 'image') { const href = attr(child, 'href') || attr(child, 'xlink:href'); if (href) result.push(href); } pending.push(...[...nodeChildren(child)].reverse()); }
  }
  return [...new Set(result)];
}
function visualAlternative(node: Element): string {
  const explicit = attr(node, 'alt') || attr(node, 'aria-label');
  if (explicit) return explicit;
  if (['img', 'image'].includes(node.tagName)) return '';
  if (node.tagName === 'svg') {
    const labels = nodeChildren(node).filter(child => element(child) && ['title', 'desc'].includes(child.tagName))
      .map(child => normalized(nodeText(child))).filter(Boolean);
    return [...new Set(labels)].join(' — ');
  }
  return normalized(nodeText(node));
}
function nodeText(node: Node, omitAnnotations = false): string {
  if ('value' in node && node.nodeName === '#text') return node.value;
  if (element(node) && ignored.has(node.tagName)) return '';
  if (element(node) && ['rt', 'rp', 'rtc'].includes(node.tagName)) return '';
  if (element(node) && node.tagName === 'ruby') return rubyData(node).groups.map(group => group.base + (group.readings.length ? `(${group.readings.join(' / ')})` : '')).join('');
  if (omitAnnotations && annotation(node)) return '';
  if (element(node) && node.tagName === 'math') return readMathML(node).text;
  if (element(node) && node.tagName === 'br') return '\n';
  if (element(node) && ['sup', 'sub'].includes(node.tagName)) return `${node.tagName === 'sup' ? '^' : '_'}{${nodeChildren(node).map(child => nodeText(child, omitAnnotations)).join('')}}`;
  if (element(node) && ['img', 'image'].includes(node.tagName)) return visualAlternative(node);
  const text = nodeChildren(node).map(child => nodeText(child, omitAnnotations)).join('');
  return element(node) && ['p', 'div', 'tr', 'td', 'th', 'table'].includes(node.tagName) ? ` ${text} ` : text;
}
function hasVisualDescendant(node: Node): boolean {
  if (element(node)) {
    if (visualTags.has(node.tagName)) return true;
    if (ignored.has(node.tagName)) return false;
  }
  return nodeChildren(node).some(hasVisualDescendant);
}
function rubyGroups(node: Element): { baseNodes: Node[]; readings: string[] }[] {
  const groups: { baseNodes: Node[]; readings: string[] }[] = [];
  let baseNodes: Node[] = [], readings: string[] = [];
  const hasVisible = (child: Node) => Boolean(nodeText(child).trim()) || hasVisualDescendant(child);
  const flush = () => {
    if (baseNodes.length || readings.length) groups.push({ baseNodes, readings });
    baseNodes = [];
    readings = [];
  };
  for (const child of nodeChildren(node)) {
    if (element(child) && child.tagName === 'rp') continue;
    if (element(child) && ['rt', 'rtc'].includes(child.tagName)) {
      const reading = normalized(nodeChildren(child).map(value => nodeText(value)).join(''));
      if (reading) readings.push(reading);
    } else {
      if (readings.length && hasVisible(child)) flush();
      if (hasVisible(child) || baseNodes.length) baseNodes.push(child);
    }
  }
  flush();
  return groups;
}
function rubyData(node: Element): EbookRuby {
  const groups = rubyGroups(node).map(group => ({
    base: normalized(group.baseNodes.map(child => nodeText(child)).join('')),
    readings: group.readings,
  }));
  return { source: serializeOuter(node), base: groups.map(group => group.base).join(''), readings: groups.flatMap(group => group.readings), groups };
}
const visualTags = new Set(['img', 'image', 'svg', 'audio', 'video']);
const blockTags = new Set([
  'p', 'div', 'section', 'article', 'main', 'header', 'footer', 'aside', 'blockquote', 'pre',
  'ul', 'ol', 'li', 'dl', 'dt', 'dd', 'figure', 'figcaption', 'hr', 'table', 'br', 'math',
  'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
]);

function formulaMarkers(reading: ReturnType<typeof readMathML>): EbookReadingPiece[] {
  const prefix = reading.alternative ? '[formula · alt ' : '$';
  const close = reading.alternative ? ']' : '$';
  const value = reading.alternative ? JSON.stringify(reading.text)
    : reading.incomplete ? reading.text : uniformFormulaWeight(reading.text);
  return wrapEbookReading([{ text: value }], EBOOK_ATOMIC_LINE_LIMIT - prefix.length - close.length, '')
    .map(part => ebookMarker(prefix + part + close));
}

function inlineMarker(kind: 'note' | 'noteref' | 'small', pieces: EbookReadingPiece[]): EbookReadingPiece {
  const body = ebookParagraph(pieces).map(piece => piece.marker ? piece
    : { text: piece.text.replace(/\]/gu, '\\]').replaceAll('\n', ' ') });
  return wrapMarker(`[${kind}: `, body, ']');
}

function framedNote(parts: EbookReadingPiece[]): EbookReadingPiece[] {
  return [
    { text: '\n' }, ebookMarker('[note]'), { text: '\n' },
    ...parts,
    { text: '\n' }, ebookMarker('[/note]'), { text: '\n' },
  ];
}
export function sectionIssue(section: EbookSectionIssues, code: string, omittedElement?: string): void {
  const codes = section.issueCodes ??= [];
  if (!codes.includes(code)) {
    codes.push(code);
  }
  if (omittedElement) {
    const omitted = section.omittedElements ??= {};
    omitted[omittedElement] = (omitted[omittedElement] ?? 0) + 1;
  }
}
const EMPTY_NAV_DEPTH: ReadonlyMap<string, number> = new Map();

class Builder {
  media?: EpubMediaCatalog;
  readonly document: EbookDocument = { metadata: {}, sections: [], texts: [], tables: [], pictures: [] };
  readonly warnings = new Set<string>(); readonly lines: string[] = [];
  readonly blocks: EbookParseResult['index']['blocks'] = [];
  readonly picturePositions: PicturePosition[] = [];
  readonly rubyLines: Record<number, RubyLineSpan[]> = {};
  private hasRubyLines = false;
  private readonly visuals = new EbookVisuals();
  private readonly stylesheetBudget = (): never => budget('Electronic book stylesheet rule budget exceeded.');
  private readonly stylesheets: EbookStylesheetCache;
  private navigationDepthByHref?: Map<string, Map<string, number>>;
  private navigationDepthSource?: readonly EbookNavigationEntry[];
  private navigationDepthLength = -1;
  private get lineCount() { return (this.packing?.lines ?? 0) + this.lines.length; }
  private get blockCount() { return (this.packing?.blocks ?? 0) + this.blocks.length; }
  textBytes = 0; viewBytes = 0; nodes = 0; cells = 0;
  constructor(readonly lim: Limits, private readonly packing?: EbookPacking) {
    this.stylesheets = new EbookStylesheetCache(lim.objects, this.stylesheetBudget);
  }
  private navigationDepthFor(href: string): ReadonlyMap<string, number> {
    const nav = this.document.navigation;
    if (!nav?.length) return EMPTY_NAV_DEPTH;
    if (!this.navigationDepthByHref || this.navigationDepthSource !== nav || this.navigationDepthLength !== nav.length) {
      const byHref = new Map<string, Map<string, number>>();
      for (const entry of nav) {
        const separator = entry.href.indexOf('#');
        if (separator < 0) continue;
        try {
          const targetHref = archivePath(entry.sourceHref, entry.href.slice(0, separator));
          const fragment = decodeURIComponent(entry.href.slice(separator + 1));
          let map = byHref.get(targetHref);
          if (!map) byHref.set(targetHref, map = new Map());
          map.set(fragment, entry.depth);
        } catch {}
      }
      this.navigationDepthByHref = byHref;
      this.navigationDepthSource = nav;
      this.navigationDepthLength = nav.length;
    }
    return this.navigationDepthByHref.get(href) ?? EMPTY_NAV_DEPTH;
  }
  add(section: EbookSection, label: string, input: string | EbookReadingPiece[], blockId = `ebook:/sections/${section.order}/blocks/${section.blocks.length + 1}`) {
    const parts = (typeof input === 'string' ? [{ text: input }] : input)
      .map(part => ({ ...part, text: clean(part.text) }));
    const text = parts.map(part => part.text).join('');
    if (!text.trim()) return;
    this.textBytes += Buffer.byteLength(text);
    if (this.textBytes > this.lim.text || this.blockCount >= this.lim.objects) budget('Electronic book text/object budget exceeded.');
    const locations: EbookLocation[] = [{ section: section.order, href: section.href, coordinateSpace: section.supplemental ? 'ebook-linked-resource' : 'ebook-spine' }];
    const startLine = this.lineCount + 1;
    const reading = label === 'code'
      ? [ebookMarker('[code]'), { text: `\n${text}\n` }, ebookMarker('[/code]')]
      : parts;
    for (const wrapped of wrapEbookPieces(reading, this.lim.width, EBOOK_CONTINUATION_MARKER)) {
      this.viewBytes += Buffer.byteLength(wrapped.text) + 1;
      if (this.viewBytes > this.lim.view || this.lineCount >= this.lim.lines) budget('Electronic book reading view exceeds its budget.');
      this.lines.push(wrapped.text);
      const number = this.lineCount;
      for (const { occurrence, start } of wrapped.pictures ?? []) {
        this.picturePositions.push([occurrence, number, start]);
      }
      if (wrapped.rubySpans?.length) {
        this.rubyLines[number] = wrapped.rubySpans;
        this.hasRubyLines = true;
      }
    }
    this.blocks.push({ blockId, label, startLine, endLine: this.lineCount, locations });
    section.blocks.push(blockId); this.document.texts.push({ blockId, label, text, locations });
    return blockId;
  }
  section(id: string, href: string, html: string, options: SectionOptions = {}) {
    if (Buffer.byteLength(html) > this.lim.xml) budget('Electronic book chapter exceeds its byte budget.');
    const hasUnsafeControls = unsafeControls.test(html);
    if (hasUnsafeControls) this.warnings.add('EBOOK_CONTROL_CHARACTERS_REMOVED: Unsafe control and bidirectional formatting characters were removed from the reading text.');
    const tree = parse(options.xhtml ? xhtmlForHtml(html, this.lim.objects) : html, { scriptingEnabled: false, sourceCodeLocationInfo: !!options.sourceOffsets?.length });
    const sourceOrder: Node[] = [], pending: { node: Node; depth: number }[] = [{ node: tree, depth: 0 }];
    while (pending.length) {
      const { node, depth } = pending.pop()!;
      if (++this.nodes > this.lim.objects || depth > this.lim.depth) budget('Electronic book HTML structure exceeds its budget.');
      sourceOrder.push(node);
      const children = nodeChildren(node);
      for (let index = children.length - 1; index >= 0; index--) pending.push({ node: children[index]!, depth: depth + 1 });
    }
    const section: EbookSection = { id, href, title: '', order: this.document.sections.length + 1, blocks: [], anchors: [], links: [], formulas: [], ...(options.spineOrdinal !== undefined ? { spineOrdinal: options.spineOrdinal } : {}), ...(options.supplemental ? { supplemental: true, linkedFrom: options.linkedFrom } : {}), ...(options.nonlinear ? { nonlinear: true } : {}) };
    this.document.sections.push(section);
    if (hasUnsafeControls) sectionIssue(section, 'EBOOK_CONTROL_CHARACTERS_REMOVED');
    const visualNodes: Element[] = [];
    const references: { node: Node; value: { blockId?: string; position?: EbookPosition } }[] = [], pictureNodes = new Map<Element, Record<string, unknown>>();
    const styles = new EbookStyles(this.lim.objects, this.stylesheetBudget, this.stylesheets);
    const navigationDepth = this.navigationDepthFor(href);
    const mathSources = new Map<Element, string>();
    const formulas = new Map<Element, ReturnType<typeof readMathML>>();
    const rubyNodes = new Map<Element, EbookRuby>();
    const styledNodes = new Map<Element, EbookStyledContent>();
    const duokanNotes = new Set<string>();
    for (const node of sourceOrder) {
      if (element(node) && attributeToken(node, 'class', 'duokan-footnote-item')) {
        const id = attr(node, 'id');
        if (id) duokanNotes.add(`#${id}`);
      }
    }
    const noteReference = (node: Element) => node.tagName === 'a' && (
      attributeToken(node, 'epub:type', 'noteref') || attributeToken(node, 'role', 'doc-noteref')
      || (duokanNotes.has(attr(node, 'href')) && attributeToken(node, 'class', 'duokan-footnote'))
    );
    section.sourceHtml = html; if (options.xhtml) section.xhtml = true; section.ruby = []; section.styledContent = []; section.styles = [];
    const styleIds = new Map<string, number>();
    this.textBytes += Buffer.byteLength(html);
    if (this.textBytes > this.lim.text) budget('Electronic book retained source exceeds its byte budget.');
    const resolveCssImport = options.stylesheet
      ? (baseHref: string, reference: string) => {
          const loaded = options.stylesheet!(reference, baseHref);
          if (!loaded) return undefined;
          if (typeof loaded === 'string') {
            const resolvedHref = /^kindle:/i.test(reference) ? reference : tryResolveEpubArchivePath(baseHref, reference, { rejectControls: true });
            return resolvedHref ? { css: loaded, resolvedHref } : undefined;
          }
          const resolvedHref = loaded.resolvedHref ?? (/^kindle:/i.test(reference) ? reference : tryResolveEpubArchivePath(baseHref, reference, { rejectControls: true }));
          return resolvedHref ? { css: loaded.css, resolvedHref, uncertainFonts: loaded.uncertainFonts } : undefined;
        }
      : undefined;
    const cssOptions = (baseHref: string) => ({ baseHref, resolveImport: resolveCssImport, maxImportDepth: Math.min(this.lim.depth, 32) });
    for (const node of sourceOrder) {
      if (element(node)) {
        if (['link', 'style'].includes(node.tagName) && (attr(node, 'media') && attr(node, 'media') !== 'all'
          || attributeToken(node, 'rel', 'alternate') || node.attrs.some(item => item.name === 'disabled'))) styles.uncertainFonts = true;
        if (node.tagName === 'base' && attr(node, 'href') || node.attrs.some(item => item.prefix === 'xml' && item.name === 'base')) styles.uncertainFonts = true;
        if (node.tagName === 'style') {
          styles.add(`${href}#style-${styles.stylesheets.length + 1}`, nodeChildren(node).map(child => 'value' in child ? child.value : '').join(''), cssOptions(href));
        }
        if (node.tagName === 'link' && attr(node, 'rel').split(/\s+/).includes('stylesheet')) {
          const linkHref = attr(node, 'href');
          const loaded = options.stylesheet?.(linkHref, href);
          if (typeof loaded === 'string') {
            const baseHref = /^kindle:/i.test(linkHref) ? linkHref : tryResolveEpubArchivePath(href, linkHref, { trim: true }) ?? href;
            styles.add(linkHref, loaded, cssOptions(baseHref));
          } else if (loaded) {
            const baseHref = loaded.resolvedHref ?? (/^kindle:/i.test(linkHref) ? linkHref : tryResolveEpubArchivePath(href, linkHref, { trim: true }) ?? href);
            styles.add(linkHref, loaded.css, cssOptions(baseHref));
            if (loaded.uncertainFonts) styles.uncertainFonts = true;
          } else styles.uncertainFonts = true;
        }
        const id = attr(node, 'id') || (node.tagName === 'a' ? attr(node, 'name') : '');
        if (id) { const value: EbookSection['anchors'][number] = { id, tag: node.tagName }; section.anchors.push(value); references.push({ node, value }); }
        if (node.tagName === 'a') {
          const filepos = attr(node, 'filepos'), href = attr(node, 'href') || (filepos ? `filepos:${/^\d+$/.test(filepos) && Number.isSafeInteger(Number(filepos)) ? Number(filepos) : `invalid:${filepos}`}` : '');
          if (href) {
            const value: EbookSection['links'][number] = { href, text: normalized(nodeText(node)), ...(noteReference(node) ? { note: true } : {}) };
            section.links.push(value); references.push({ node, value });
          }
        }
        if (node.tagName === 'math') mathSources.set(node, serializeOuter(node));
        if (node.tagName === 'ruby') { const value = rubyData(node); rubyNodes.set(node, value); section.ruby.push(value); }
        if (ignored.has(node.tagName) && !['head', 'style'].includes(node.tagName)) { sectionIssue(section, 'EBOOK_ACTIVE_CONTENT_OMITTED', node.tagName); this.warnings.add('EBOOK_ACTIVE_CONTENT_OMITTED: Active and embedded content was omitted; scripts and external resources were not executed or fetched.'); }
        if (visualTags.has(node.tagName)) {
          let parent = node.parentNode, nestedSvg = false;
          while (parent && element(parent)) { if (parent.tagName === 'svg') { nestedSvg = true; break; } parent = parent.parentNode; }
          if (!nestedSvg) visualNodes.push(node);
        }
      }
    }
    const imageMarkers = new Map<Element, { piece: () => EbookReadingPiece; index: number }>();
    const runningText = new WeakMap<Element, boolean>();
    for (const node of visualNodes) {
      const sources = visualReferences(node), alt = visualAlternative(node), kind = node.tagName;
      const style = styles.style(node).values;
      const parent = node.parentNode;
      let inlineImage = false;
      if (['img', 'image'].includes(kind) && parent && element(parent)) {
        if (!runningText.has(parent)) runningText.set(parent, nodeChildren(parent).some(child =>
          'value' in child && child.nodeName === '#text' && Boolean(child.value.trim())));
        inlineImage = smallInlineGraphic(style, runningText.get(parent)!);
      }
      const isMedia = kind === 'audio' || kind === 'video';
      const mediaRoute = isMedia && this.media?.bind(section.href, sources, kind);
      const picture = {
        ...(mediaRoute && { mediaRoute }),
        source: sources[0] ?? '', ...(sources.length > 1 ? { sources } : {}), alt, kind,
        ...(inlineImage ? { inlineImage: true } : {}),
        ...(kind === 'svg' ? { inlineSvg: serializeOuter(node) } : {}),
        section: section.order, href: section.href, pixelsIncluded: false,
      };
      const index = this.document.pictures.length;
      this.document.pictures.push(picture);
      pictureNodes.set(node, picture);
      imageMarkers.set(node, { index, piece: () => this.visuals.marker(node, picture, index + 1, attr(node, 'title'),
        nodeText, n => staticHiddenReason(n) || Number(styles.style(n).values.opacity) === 0, this.lim.width) });
    }
    if (visualNodes.length) {
      this.warnings.add('EBOOK_VISUAL_CONTENT_OMITTED: Images and media use markers linked to source occurrences.');
    }
    const records = projectEbookCharacters(sourceOrder, href, styles, options.fontLookup, archivePath, () => {
      this.warnings.add('SYMBOL_PUA_UNMAPPED: Unrecognized font symbols have been marked in the text.');
      sectionIssue(section, 'SYMBOL_PUA_UNMAPPED');
    }, bytes => {
      this.textBytes += bytes;
      if (this.textBytes > this.lim.text) budget('Electronic book character evidence exceeds its byte budget.');
    });
    if (records.length) section.characterRecovery = records;
    for (const [node, source] of mathSources) {
      const reading = readMathML(node);
      formulas.set(node, reading);
      section.formulas.push({ source, text: reading.text });
      if (reading.incomplete) {
        sectionIssue(section, 'EBOOK_FORMULA_UNVERIFIED');
        this.warnings.add('EBOOK_FORMULA_UNVERIFIED: Some formula structure is incomplete.');
      }
    }
    if (options.sourceOffsets?.length) {
      const starts = new Map<number, Node>(), textRanges: { start: number; end: number; node: Node }[] = [];
      for (const node of sourceOrder) {
        const location = node.sourceCodeLocation; if (!location) continue;
        if (element(node)) starts.set(location.startOffset, node);
        else if (node.nodeName === '#text') textRanges.push({ start: location.startOffset, end: location.endOffset, node });
      }
      textRanges.sort((a, b) => a.start - b.start); section.sourcePositions = [];
      for (const offset of new Set(options.sourceOffsets)) {
        let node = starts.get(offset);
        if (!node) {
          let low = 0, high = textRanges.length;
          while (low < high) { const middle = low + high >>> 1; if (textRanges[middle]!.start <= offset) low = middle + 1; else high = middle; }
          const range = textRanges[low - 1];
          if (range && offset < range.end) node = range.node;
        }
        if (!node) continue;
        const value: NonNullable<EbookSection['sourcePositions']>[number] = { offset }; section.sourcePositions.push(value); references.push({ node, value });
      }
    }
    section.stylesheets = styles.stylesheets;
    for (const [sourceId, node] of sourceOrder.entries()) if (element(node) && !ignored.has(node.tagName) && (node.attrs.length || Object.keys(styles.style(node).own).length)) {
      const style = styles.style(node), styleKey = JSON.stringify(style);
      let styleId = styleIds.get(styleKey);
      if (styleId === undefined) { styleId = section.styles.length; styleIds.set(styleKey, styleId); section.styles.push(style); }
      const value: EbookStyledContent = { sourceId, tag: node.tagName, attributes: Object.fromEntries(node.attrs.map(item => [item.prefix ? `${item.prefix}:${item.name}` : item.name, item.value])), styleId };
      styledNodes.set(node, value); section.styledContent.push(value);
      if (attr(node, 'aid')) references.push({ node, value });
    }
    const body = nodeChildren(nodeChildren(tree).find(node => element(node) && node.tagName === 'html') ?? tree).find(node => element(node) && node.tagName === 'body') ?? tree;
    let buffer: EbookReadingPiece[] = [], bufferLabel = 'paragraph', bufferHeadingLevel = 0, bufferIndented = false, activeQuoteDepth = 0;
    let listItem: { indent: string; marker: string; started: boolean } | undefined;
    const listCounters = new Map<Element, number>();
    const nodeBlocks = new Map<Node, string>(), contributors = new Set<Node>();
    const bind = (node: Node, blockId: string | undefined) => {
      if (!blockId) return;
      let current: Node | null = node;
      while (current) { if (!nodeBlocks.has(current)) nodeBlocks.set(current, blockId); current = 'parentNode' in current ? current.parentNode : null; }
    };
    const bindRendered = (node: Node, blockId: string | undefined, skipCaption = false) => {
      if (!blockId) return;
      const pending = [node];
      while (pending.length) {
        const current = pending.pop()!;
        if (element(current)) {
          if (ignored.has(current.tagName) || ['rt', 'rp', 'rtc'].includes(current.tagName) || skipCaption && current.tagName === 'caption' || current !== node && current.tagName === 'table') continue;
          if (visualTags.has(current.tagName) || ['br', 'math', 'sup', 'sub', 'ruby', 'rt', 'rp'].includes(current.tagName)
            || annotation(current)) bind(current, blockId);
          if (current.tagName === 'math') continue;
        } else if ('value' in current && current.nodeName === '#text' && current.value.trim()) bind(current, blockId);
        pending.push(...nodeChildren(current));
      }
    };
    const flush = () => {
      const parts = ebookParagraph(buffer);
      const headingLevel = bufferHeadingLevel;
      const list = !headingLevel && bufferLabel === 'paragraph' ? listItem : undefined;
      const quoteDepth = !headingLevel && !list ? Math.min(activeQuoteDepth || (bufferIndented ? 1 : 0), 6) : 0;
      const label = headingLevel ? 'section_header' : list ? 'list_item' : quoteDepth ? 'indented_block' : bufferLabel;
      const prefix = headingLevel ? `${'#'.repeat(headingLevel)} `
        : list ? (list.started ? `${list.indent}${' '.repeat(list.marker.length)}` : `${list.indent}${list.marker}`)
        : quoteDepth ? '> '.repeat(quoteDepth) : '';
      const blockId = this.add(section, label, prefix && parts.length ? [ebookMarker(prefix), ...parts] : parts);
      if (blockId && list) list.started = true;
      if (blockId) for (const node of contributors) {
        bind(node, blockId);
        if (element(node) && node.tagName === 'ruby') bindRendered(node, blockId);
      }
      contributors.clear();
      buffer = [];
      bufferLabel = 'paragraph';
      bufferHeadingLevel = 0;
      bufferIndented = false;
    };
    const hasBlockChild = new Set<Node>();
    for (let index = sourceOrder.length - 1; index >= 0; index--) {
      const node = sourceOrder[index]!;
      if (nodeChildren(node).some(child => hasBlockChild.has(child) || element(child) && blockTags.has(child.tagName) && child.tagName !== 'br'
        && (child.tagName !== 'math' || attr(child, 'display') === 'block'))) {
        hasBlockChild.add(node);
      }
    }
    const sourcePiece = (node: Node, text: string, collect: boolean): EbookReadingPiece[] => {
      if (collect && text.trim()) contributors.add(node);
      return text ? [{ text }] : [];
    };
    const hasUnstyledChild = new WeakMap<Element, boolean>();
    const smaller = (node: Element, style: EbookStyle) => {
      const parent = node.parentNode;
      if (!parent || !element(parent)) return false;
      if (!isSmallerInlineStyle(style, styles.style(parent))) return false;
      const cached = hasUnstyledChild.get(parent);
      if (cached !== undefined) return cached;
      const unstyled = nodeChildren(parent).some(sibling => {
        if (!element(sibling)) return 'value' in sibling && sibling.nodeName === '#text' && sibling.value.trim();
        const siblingStyle = styles.style(sibling);
        return !siblingStyle.own['font-size'] && !inlineScript(sibling.tagName, siblingStyle)
          && !annotation(sibling) && !visualTags.has(sibling.tagName) && normalized(nodeText(sibling));
      });
      hasUnstyledChild.set(parent, unstyled);
      return unstyled;
    };
    const referencedIds = new Set<string>();
    for (const node of sourceOrder) {
      if (!element(node) || node.tagName !== 'a') continue;
      const rawHref = attr(node, 'href').trim();
      const hashPos = rawHref.indexOf('#');
      if (hashPos >= 0) {
        const targetId = rawHref.slice(hashPos + 1).trim();
        if (targetId) referencedIds.add(targetId);
      }
    }
    const isPopupFootnote = (node: Element): boolean => {
      if (!annotation(node) && node.tagName !== 'aside') return false;
      const ownId = attr(node, 'id').trim();
      if (ownId && referencedIds.has(ownId)) return true;
      for (const child of nodeChildren(node)) {
        if (element(child)) {
          const childId = attr(child, 'id').trim();
          if (childId && referencedIds.has(childId)) return true;
        }
      }
      return false;
    };
    const staticHiddenReason = (node: Element): EbookHiddenBlock['reason'] | undefined => {
      if (isPopupFootnote(node)) return undefined;
      const hiddenAttr = node.attrs.find(item => item.name === 'hidden');
      if (hiddenAttr && hiddenAttr.value.toLowerCase() !== 'until-found') return 'html-hidden';
      const computed = styles.style(node);
      const display = computed.values.display?.trim().toLowerCase();
      if (display === 'none') return 'display-none';
      const visibility = computed.values.visibility?.trim().toLowerCase();
      if (visibility === 'hidden' || visibility === 'collapse') return 'visibility-hidden';
      return undefined;
    };
    const recordHidden = (node: Element, reason: EbookHiddenBlock['reason']) => {
      const hiddenText = normalized(nodeText(node, true));
      if (!hiddenText) return;
      const entry: EbookHiddenBlock = { reason, tag: node.tagName, text: hiddenText.slice(0, this.lim.width) };
      this.textBytes += Buffer.byteLength(entry.text) + 32;
      if (this.textBytes > this.lim.text) budget('Electronic book hidden content exceeds its byte budget.');
      (section.hiddenBlocks ??= []).push(entry);
    };
    const inline = (node: Node, inNote: boolean, inScript = false, collect = true): EbookReadingPiece[] => {
      if (!element(node)) {
        return 'value' in node && node.nodeName === '#text'
          ? sourcePiece(node, clean(node.value).replace(/\s+/gu, ' '), collect) : [];
      }
      const tag = node.tagName;
      if (ignored.has(tag) || ['rt', 'rp', 'rtc'].includes(tag)) return [];
      const hiddenReason = staticHiddenReason(node);
      if (hiddenReason) {
        if (collect) recordHidden(node, hiddenReason);
        return [];
      }
      const visual = imageMarkers.get(node);
      if (visual) {
        if (collect) contributors.add(node);
        return [visual.piece()];
      }
      if (tag === 'ruby') {
        const output: EbookReadingPiece[] = [];
        for (const group of rubyGroups(node)) {
          const basePieces = group.baseNodes.flatMap(child => inline(child, inNote, inScript, collect));
          const normalizedBase = ebookParagraph(basePieces)
            .map(p => p.marker ? p : { ...p, text: p.text.replaceAll('\n', ' ') })
            .filter(p => p.text.length > 0);
          const reading = group.readings.join(' / ');
          if (!normalizedBase.length && !reading) continue;
          const hasRichBase = normalizedBase.some(p => p.marker || p.pictures?.length || p.ruby);
          if (!hasRichBase) {
            const baseText = normalizedBase.map(p => p.text).join('');
            const text = baseText + (reading ? `(${reading})` : '');
            if (text) output.push(reading ? { text, ruby: { base: baseText, reading } } : { text });
          } else {
            output.push(...normalizedBase);
            if (reading) output.push({ text: `(${reading})`, ruby: { base: '', reading } });
          }
        }
        if (collect && output.length) contributors.add(node);
        return output;
      }
      if (tag === 'br') return [{ text: '\n' }];
      if (tag === 'math') {
        if (collect) contributors.add(node);
        return formulaMarkers(formulas.get(node)!);
      }
      const isNote = annotation(node);
      const isNoteReference = noteReference(node);
      const style = styles.style(node), script = inlineScript(tag, style);
      let parts = nodeChildren(node).flatMap(child => inline(child, inNote || isNote, inScript || !!script, collect));
      if (!parts.some(part => part.text.trim())) return parts;
      if (script) {
        const scriptBody = ebookParagraph(parts).map(part => ({ ...part, text: part.text.replaceAll('\n', ' ') }));
        const values = wrapEbookPieces(scriptBody, EBOOK_ATOMIC_LINE_LIMIT - 3, '');
        parts = values.map(value => wrapMarker(script === 'super' ? '^{' : '_{', [value], '}'));
      } else if (!inNote && !isNote && !inScript && !blockTags.has(tag) && !parts.some(part => part.text.includes('\n'))
        && smaller(node, style)) {
        const small = inlineMarker('small', parts);
        if (small.text.length <= EBOOK_ATOMIC_LINE_LIMIT) parts = [small];
        else parts = wrapEbookPieces(ebookParagraph(parts), EBOOK_ATOMIC_LINE_LIMIT - 16, '')
          .map(value => wrapMarker('[small: ', [value], ']'));
      }
      if (isNote) {
        const note = inlineMarker('note', parts);
        parts = note.text.length > EBOOK_ATOMIC_LINE_LIMIT ? framedNote(parts) : [note];
      }
      if ((tag === 'i' || tag === 'em') && parts.every(part => !part.marker && !part.ruby)) {
        const lines = parts.map(part => part.text).join('').split('\n');
        parts = lines.flatMap((text, i): EbookReadingPiece[] => {
          const before = i ? [{ text: '\n' }] : [];
          const marked = `<${tag}>${escapeEbookInline(text.trim())}</${tag}>`;
          if (!text.trim() || marked.length > EBOOK_ATOMIC_LINE_LIMIT) return [...before, { text }];
          return [...before, { text: text.match(/^\s*/u)![0] }, ebookMarker(marked), { text: text.match(/\s*$/u)![0] }];
        });
      }
      if (isNoteReference) {
        const reference = inlineMarker('noteref', parts);
        if (reference.text.length <= EBOOK_ATOMIC_LINE_LIMIT) parts = [reference];
      }
      if (collect && (script || isNote || isNoteReference)) contributors.add(node);
      return blockTags.has(tag) ? [{ text: ' ' }, ...parts, { text: ' ' }] : parts;
    };
    const standalone = (node: Node, label: string, piece: EbookReadingPiece) => {
      flush();
      const blockId = this.add(section, label, [piece]);
      bind(node, blockId);
    };
    const append = (parts: EbookReadingPiece[]) => {
      for (const piece of parts) buffer.push(piece);
    };
    const walk = (node: Node, listDepth = 0, inNote = false) => {
      if (!element(node)) {
        append(inline(node, inNote));
        return;
      }
      const tag = node.tagName;
      if (ignored.has(tag)) { if (!['head', 'style'].includes(tag)) this.warnings.add('EBOOK_ACTIVE_CONTENT_OMITTED: Active and embedded content was omitted; scripts and external resources were not executed or fetched.'); return; }
      if (tag === 'rt' || tag === 'rp' || tag === 'rtc') return;
      const hiddenReason = staticHiddenReason(node);
      if (hiddenReason) {
        recordHidden(node, hiddenReason);
        return;
      }
      const isNote = annotation(node);
      const visual = imageMarkers.get(node);
      if (visual) {
        const parent = node.parentNode;
        const inlineImage = ['img', 'image'].includes(tag) && parent && element(parent)
          && !['body', 'figure', 'div', 'section', 'article', 'main'].includes(parent.tagName);
        if (inlineImage) append(inline(node, inNote));
        else {
          flush();
          bind(node, this.add(section, 'picture', [visual.piece()], `ebook:/pictures/${visual.index}`));
        }
        return;
      }
      if (tag === 'br') { contributors.add(node); buffer.push({ text: '\n' }); return; }
      if (tag === 'math') {
        const parent = node.parentNode;
        if (attr(node, 'display') !== 'block' && parent && element(parent) && !['body', 'section', 'article', 'main'].includes(parent.tagName)) {
          append(inline(node, inNote));
        } else {
          flush();
          bind(node, this.add(section, 'formula', formulaMarkers(formulas.get(node)!)));
        }
        return;
      }
      if (tag === 'table') {
        flush();
        if (isNote) standalone(node, 'note_start', ebookMarker('[note]'));
        const layout = ebookLayout(node, staticHiddenReason);
        if (layout) {
          this.cells += layout.kind === 'container' ? 1 : 3 * layout.cells.length;
          if (this.cells > this.lim.cells) budget('Electronic book table cell budget exceeded.');
          if (layout.kind === 'container') {
            walk(layout.cell, listDepth, inNote || isNote);
            flush();
          } else {
            for (const row of layout.cells) {
              const parts = row.map(cell => ebookParagraph(inline(cell, inNote || isNote, false, false)));
              const body = parts.flatMap((part, i) => i ? [{ text: ' ' }, ...part] : part);
              const id = this.add(section, 'formula', ebookParagraph(body, parts[0]!.length ? '' : '  '));
              for (const cell of row) { bind(cell, id); bindRendered(cell, id); }
            }
          }
          if (isNote) standalone(node, 'note_end', ebookMarker('[/note]'));
          return;
        }
        const blockId = this.table(section, node, (source, blockId) => {
          if (blockId && element(source) && source.tagName === 'table') nodeBlocks.set(source, blockId);
          bind(source, blockId); bindRendered(source, blockId, element(source) && source.tagName === 'table');
        }, source => inline(source, inNote || isNote, false, false));
        if (blockId) {
          nodeBlocks.set(node, blockId);
          if (isNote) standalone(node, 'note_end', ebookMarker('[/note]'));
          return;
        }
        // Non-tabular <table> with zero cells (e.g. layout wrapper around <div>): walk children as ordinary flow.
        for (const child of nodeChildren(node)) walk(child, listDepth, inNote || isNote);
        flush();
        if (isNote) standalone(node, 'note_end', ebookMarker('[/note]'));
        return;
      }
      if (/^h[1-6]$/.test(tag)) {
        flush();
        const title = normalized(nodeText(node, true));
        if (!section.title && title) section.title = title;
        const body = ebookParagraph(inline(node, inNote, false, false));
        if (!body.length) return;
        const blockId = this.add(section, 'section_header', [ebookMarker(`${'#'.repeat(Number(tag[1]))} `), ...body]);
        bind(node, blockId);
        bindRendered(node, blockId);
        return;
      }
      if (tag === 'li') {
        flush(); contributors.add(node); let marker = '- ';
        if (node.parentNode && element(node.parentNode) && node.parentNode.tagName === 'ol') {
          const parent = node.parentNode, value = attr(node, 'value');
          const current = /^-?\d+$/.test(value) && Number.isSafeInteger(Number(value)) ? Number(value) : listCounters.get(parent) ?? 1;
          marker = `${current}. `; listCounters.set(parent, current + (parent.attrs.some(item => item.name === 'reversed') ? -1 : 1));
        }
        if (styles.style(node).values['list-style-type'] === 'none') marker = '';
        const blockNote = isNote && hasBlockChild.has(node);
        if (blockNote) standalone(node, 'note_start', ebookMarker('[note]'));
        const enclosingItem = listItem;
        listItem = { indent: '  '.repeat(Math.min(listDepth, 12)), marker, started: false };
        if (isNote && !blockNote) append(inline(node, inNote));
        else for (const child of nodeChildren(node)) walk(child, listDepth + 1, inNote || isNote);
        flush();
        listItem = enclosingItem;
        if (blockNote) standalone(node, 'note_end', ebookMarker('[/note]'));
        return;
      }
      const block = blockTags.has(tag);
      if (!block && !hasBlockChild.has(node)) {
        append(inline(node, inNote));
        return;
      }
      const style = styles.style(node);
      const paragraph = (tag === 'p' || (tag === 'div' && !hasBlockChild.has(node))) && normalized(nodeText(node));
      let navDepth: number | undefined;
      if (paragraph && navigationDepth.size) {
        const pending = [node as Node];
        while (pending.length) {
          const current = pending.pop()!;
          if (element(current)) {
            const depth = navigationDepth.get(attr(current, 'id') || attr(current, 'name'));
            if (depth !== undefined) { navDepth = depth; break; }
          }
          pending.push(...nodeChildren(current));
        }
      }
      let heading = paragraph && !ebookOrnament.test(paragraph)
        ? (styleHeading(style, { allowMarginOnly: tag === 'p', tocTargeted: navDepth !== undefined })
          ?? uniformInlineHeading(node, styles, { tocTargeted: navDepth !== undefined }))
        : undefined;
      if (heading && navDepth !== undefined) heading = Math.min(6, navDepth + 1);
      const entersQuote = tag === 'blockquote';
      const styledIndented = tag === 'p' && styleIndented(style) && Boolean(paragraph);
      if (block) flush();
      if (tag === 'ol') {
        const start = attr(node, 'start'), reversed = node.attrs.some(item => item.name === 'reversed');
        listCounters.set(node, /^-?\d+$/.test(start) && Number.isSafeInteger(Number(start)) ? Number(start) : reversed ? nodeChildren(node).filter(child => element(child) && child.tagName === 'li').length : 1);
      }
      const blockNote = isNote && (hasBlockChild.has(node) || tag === 'pre');
      if (blockNote) standalone(node, 'note_start', ebookMarker('[note]'));
      if (tag === 'pre') {
        const blockId = this.add(section, 'code', nodeText(node));
        bind(node, blockId);
        bindRendered(node, blockId);
        contributors.clear();
        if (blockNote) standalone(node, 'note_end', ebookMarker('[/note]'));
        return;
      }
      if (heading) {
        bufferHeadingLevel = heading;
        const title = normalized(nodeText(node, true));
        if (!section.title) section.title = title;
        else if (/^\d+$/.test(section.title) && title) section.title += `. ${title}`;
      } else if (styledIndented) {
        bufferIndented = true;
      }
      if (entersQuote) activeQuoteDepth++;
      try {
        if ((isNote && !blockNote) || (inlineScript(tag, style) && !hasBlockChild.has(node))) append(inline(node, inNote));
        else for (const child of nodeChildren(node)) walk(child, listDepth, inNote || isNote);
        if (block) flush();
      } finally {
        if (entersQuote) activeQuoteDepth--;
      }
      if (blockNote) standalone(node, 'note_end', ebookMarker('[/note]'));
    };
    for (const node of nodeChildren(body)) walk(node);
    flush();
    // Recover CSS background-image illustrations on otherwise empty visual sections
    // (e.g. cover/divider pages rendered via `<body class="cover">` or inline `background-image`).
    if (!section.blocks.length && !section.hiddenBlocks?.length) {
      const htmlNode = nodeChildren(tree).find(node => element(node) && node.tagName === 'html');
      const candidates: Element[] = [];
      if (htmlNode && element(htmlNode)) candidates.push(htmlNode);
      if (element(body)) {
        const pendingBg: Element[] = [body];
        while (pendingBg.length) {
          const current = pendingBg.shift()!;
          if (ignored.has(current.tagName) || staticHiddenReason(current)) continue;
          candidates.push(current);
          for (const child of nodeChildren(current)) if (element(child)) pendingBg.push(child);
        }
      }
      const seenBg = new Set<string>();
      for (const candidate of candidates) {
        const style = styles.style(candidate);
        const bgValue = style.own['background-image'];
        if (!bgValue || !/\burl\s*\(/i.test(bgValue)) continue;
        const bgEvidence = style.evidence.find(item => item.property === 'background-image');
        const originHref = bgEvidence?.href ?? '#inline';
        const baseHref = originHref === '#inline' || originHref.startsWith(`${section.href}#`)
          ? section.href
          : styles.baseHref(originHref, /^kindle:/i.test(originHref) ? originHref
            : tryResolveEpubArchivePath(section.href, originHref, { trim: true }) ?? section.href);
        for (const rawUrl of ebookCssUrls(bgValue)) {
          const trimmed = rawUrl.trim();
          if (!trimmed || trimmed.startsWith('#')) continue;
          const isKindle = /^kindle:embed:[0-9a-v]+(?:\?[^#\s]*)?$/i.test(trimmed);
          const isDataImg = /^data:image\//i.test(trimmed);
          const isLocal = !isKindle && !isDataImg && Boolean(tryResolveEpubArchivePath(baseHref, trimmed, { trim: true }));
          if (!isKindle && !isDataImg && !isLocal) continue;
          const key = JSON.stringify([baseHref, trimmed]);
          if (seenBg.has(key)) continue;
          seenBg.add(key);
          const index = this.document.pictures.length;
          const picture: Record<string, unknown> = {
            source: trimmed, alt: '', kind: 'img', cssBackground: true,
            section: section.order, href: baseHref, pixelsIncluded: false,
          };
          this.document.pictures.push(picture);
          const blockId = this.add(section, 'picture', [ebookVisualMarker(`[figure figures/${index + 1}]`, index + 1)], `ebook:/pictures/${index}`);
          if (blockId) {
            picture.blockId = blockId;
            bind(candidate, blockId);
          }
          this.warnings.add('EBOOK_VISUAL_CONTENT_OMITTED: Images and media use markers linked to source occurrences.');
        }
      }
    }
    const unbound = new Set<Node>();
    for (const { node } of references) if (!nodeBlocks.has(node)) unbound.add(node);
    const boundaries = new Map<Node, { kind: 'before' | 'after'; blockId: string }>();
    if (unbound.size) {
      const waiting: Node[] = [];
      let lastBlock: string | undefined;
      for (const node of sourceOrder) {
        const blockId = nodeBlocks.get(node);
        if (blockId) {
          for (const preceding of waiting) boundaries.set(preceding, { kind: 'before', blockId });
          waiting.length = 0;
          lastBlock = blockId;
        } else if (unbound.has(node)) waiting.push(node);
      }
      if (lastBlock) for (const trailing of waiting) boundaries.set(trailing, { kind: 'after', blockId: lastBlock });
    }
    for (const reference of references) {
      const blockId = nodeBlocks.get(reference.node);
      let ancestor: Node | null = reference.node, omitted = false;
      while (ancestor) { if (element(ancestor) && ignored.has(ancestor.tagName)) { omitted = true; break; } ancestor = 'parentNode' in ancestor ? ancestor.parentNode : null; }
      if (blockId) reference.value.blockId = blockId;
      else if (omitted) reference.value.position = { kind: 'omitted' };
      else {
        const boundary = boundaries.get(reference.node);
        reference.value.position = boundary ?? { kind: 'section' };
        if (boundary) reference.value.blockId = boundary.blockId;
      }
    }
    for (const [node, value] of [...styledNodes, ...rubyNodes] as [Element, EbookStyledContent | EbookRuby][]) { const blockId = nodeBlocks.get(node); if (blockId) value.blockId = blockId; }
    for (const [node, picture] of pictureNodes) { const blockId = nodeBlocks.get(node); if (blockId) picture.blockId = blockId; }
    if (!section.title) {
      const head = nodeChildren(nodeChildren(tree).find(node => element(node) && node.tagName === 'html') ?? tree).find(node => element(node) && node.tagName === 'head');
      const title = head && nodeChildren(head).find(node => element(node) && node.tagName === 'title');
      section.title = (title && normalized(nodeText(title))) || `Section ${section.order}`;
    }
    if (!section.blocks.length && !emptyMobiTrailer(sourceOrder, options)) {
      sectionIssue(section, 'EBOOK_EMPTY_SECTION');
      this.warnings.add('EBOOK_EMPTY_SECTION: A spine/text section produced no reading blocks; source completeness is unverified.');
    }
    this.packing?.finishSection(section, this.lines, this.blocks, this.document.texts);
    if ((this.packing?.sourceBytes ?? 0) + this.viewBytes > this.lim.text) {
      budget('Electronic book artifact set exceeds its byte budget.');
    }
    return section;
  }
  table(section: EbookSection, table: Element, bind: (node: Node, blockId: string | undefined) => void,
    render: (node: Node) => EbookReadingPiece[], depth = 0, parentTable?: EbookTable['parentTable']): string | undefined {
    if (depth > this.lim.depth || this.document.tables.length >= this.lim.objects) budget('Electronic book nested table structure exceeds its budget.');
    const rows: Element[] = [];
    const findRows = (node: Node) => { for (const child of nodeChildren(node)) { if (!element(child)) continue; if (child.tagName === 'table') continue; if (child.tagName === 'tr') rows.push(child); else findRows(child); } };
    findRows(table);
    const data: EbookTableCell[] = [];
    const cells: { node: Element; data: EbookTableCell; row: number; column: number }[] = [], occupied = new Set<string>(); let columns = 0;
    for (const [r, row] of rows.entries()) {
      let column = 0;
      for (const cell of nodeChildren(row).filter((node): node is Element => element(node) && ['td', 'th'].includes(node.tagName))) {
        while (occupied.has(`${r}:${column}`)) column++;
        const span = (name: string) => { const value = attr(cell, name); if (!value) return 1; if (!/^\d+$/.test(value)) fail('Invalid electronic book table span.'); const number = Number(value); if (!Number.isSafeInteger(number) || number < 1 || number > this.lim.cells) fail('Unsupported electronic book table span.'); return number; };
        const rowSpan = span('rowspan'), colSpan = span('colspan');
        if (r + rowSpan > rows.length) fail('Electronic book table row span exceeds its rows.');
        this.cells += rowSpan * colSpan;
        if (this.cells > this.lim.cells) budget('Electronic book table cell budget exceeded.');
        for (let rr = r; rr < r + rowSpan; rr++) for (let cc = column; cc < column + colSpan; cc++) { const key = `${rr}:${cc}`; if (occupied.has(key)) fail('Overlapping electronic book table cells.'); occupied.add(key); }
        const value: EbookTableCell = { text: '', start_row_offset_idx: r, start_col_offset_idx: column, row_span: rowSpan, col_span: colSpan };
        if (cell.tagName === 'th') {
          const scope = attr(cell, 'scope')?.toLowerCase();
          value.headerScope = scope === 'row' || scope === 'col' || scope === 'rowgroup' || scope === 'colgroup' ? scope : 'auto';
        }
        data.push(value); cells.push({ node: cell, data: value, row: r, column });
        column += colSpan; columns = Math.max(columns, column);
      }
    }
    if (!rows.length || !columns) return undefined;
    const index = this.document.tables.length, self_ref = `#/tables/${index}`;
    const result: EbookTable = { self_ref, cellHeaderPolicy: 'explicit', data: { num_rows: rows.length, num_cols: columns, table_cells: data },
      ...(parentTable ? { parentTable } : {}) };
    this.document.tables.push(result);
    const caption = nodeChildren(table).find(node => element(node) && node.tagName === 'caption');
    if (caption) bind(caption, this.add(section, 'caption', ebookParagraph(render(caption))));
    const marker = `[Table ${index + 1}; ${rows.length} rows x ${columns} columns]`;
    const blockId = this.add(section, 'table', [ebookMarker(marker)], self_ref);
    bind(table, blockId);
    for (const cell of cells) {
      const nestedAncestors = new Set<Node>(), pending = [cell.node as Node];
      while (pending.length) {
        const current = pending.pop()!;
        if (element(current) && ignored.has(current.tagName)) continue;
        if (element(current) && current.tagName === 'table') {
          let parent: Node | null = current;
          while (parent && parent !== cell.node) { nestedAncestors.add(parent); parent = 'parentNode' in parent ? parent.parentNode : null; }
          nestedAncestors.add(cell.node); continue;
        }
        pending.push(...nodeChildren(current));
      }
      const content = (node: Node): EbookCellPiece[] => {
        if (element(node) && node.tagName === 'table') {
          const childIndex = this.document.tables.length, childRef = `#/tables/${childIndex}`;
          const isNote = annotation(node);
          if (isNote) this.add(section, 'note_start', [ebookMarker('[note]')]);
          const nestedId = this.table(section, node, bind, render, depth + 1, { self_ref, row: cell.row, column: cell.column });
          if (isNote) this.add(section, 'note_end', [ebookMarker('[/note]')]);
          if (!nestedId) return nodeChildren(node).flatMap(content);
          (result.nestedTables ??= []).push({ self_ref: childRef, row: cell.row, column: cell.column });
          return [{ text: ebookNestedMarker(childRef), marker: true, table: childRef }];
        }
        if (!nestedAncestors.has(node)) return render(node);
        let parts = nodeChildren(node).flatMap(content);
        if (element(node)) {
          if (['sup', 'sub'].includes(node.tagName)) {
            parts = [{ text: node.tagName === 'sup' ? '^{' : '_{', marker: true, boundary: 'open' },
              ...parts, { text: '}', marker: true, boundary: 'close' }];
          }
          if (annotation(node)) {
            parts = [{ text: '[note: ', marker: true, boundary: 'open' },
              ...parts, { text: ']', marker: true, boundary: 'close' }];
          }
          if (['p', 'div', 'tr', 'td', 'th'].includes(node.tagName)) parts = [{ text: ' ' }, ...parts, { text: ' ' }];
        }
        return parts;
      };
      const pieces = content(cell.node).map(piece => ({ ...piece, text: clean(piece.text) }));
      Object.assign(cell.data, ebookTableCell(pieces, this.picturePositions));
      this.textBytes += Buffer.byteLength(cell.data.text);
      if (this.textBytes > this.lim.text) budget('Electronic book table text exceeds its byte budget.');
    }
    return blockId;
  }
  finish(): EbookParseResult {
    const count = this.document.sections.length;
    for (const section of this.document.sections) for (const link of section.links) link.target = resolveEbookTarget(this.document, section.href, link.href);
    for (const item of this.document.navigation ?? []) {
      item.target = resolveEbookTarget(this.document, item.sourceHref, item.href);
      if (item.target.kind !== 'internal' || item.target.section === undefined || !item.text) continue;
      const section = this.document.sections[item.target.section - 1];
      if (section && section.title === `Section ${section.order}` && item.target.blockId === section.blocks[0]) section.title = item.text;
    }
    if (!this.blockCount && !this.document.pictures.length) this.warnings.add('EBOOK_NO_READABLE_CONTENT: The selected book content produced no reading text or image placeholders; source completeness is unverified.');
    const hasKnownLoss = [...this.warnings].some(warning => ebookWarningHasKnownLoss(warning, this.document.sections));
    const coverage = { processing: 'complete', unit: 'ebook-section', processedUnits: count, totalUnits: count, sourceCompleteness: 'not-verified', semanticQuality: hasKnownLoss ? 'known-loss' : 'not-verified', visualPixelsIncluded: false,
      ...(this.document.sections.some(section => section.spineOrdinal !== undefined) ? { originalSpineSections: this.document.sections.filter(section => section.spineOrdinal !== undefined).length, linkedResourceSections: this.document.sections.filter(section => section.supplemental).length } : {}),
      scope: 'EPUB package spine and actually linked manifest HTML resources, or MOBI/KF8 text sections; static HTML text and tables', limitations: ['Static type/class/id child/descendant CSS cascades preserve semantic styles; full CSS layout, conditional rules, pseudo-selectors and visibility are retained in source without rendering.', 'Fixed page numbers are not available.', 'External resources and active content are not fetched or executed.'] };
    return { document: this.document, view: this.lines.length ? this.lines.join('\n') + '\n' : '', index: { totalLines: this.lineCount, blocks: this.blocks,
      ...(this.picturePositions.length ? { picturePositions: this.picturePositions } : {}), ...(this.hasRubyLines ? { rubyLines: this.rubyLines } : {}) }, warnings: [...this.warnings], coverage };
  }
}

export async function parseEbook(source: string, format: string, config: DocumentConfig, resourceDir: string, packing?: EbookPacking, loadPackage?: LoadPackage): Promise<EbookParseResult & { bytes: Buffer; archive?: EbookArchive }> {
  if (!isEbook(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', `Unsupported electronic book format: ${format}.`);
  const info = await stat(source);
  if (!info.isFile() || info.size <= 0) fail('Electronic book input is not a nonempty regular file.');
  if (info.size > config.maxInputBytes) budget('Electronic book input exceeds its byte budget.');
  const bytes = await readFile(source);
  if (bytes.length !== info.size || bytes.length > config.maxInputBytes) fail('Electronic book input changed during reading.');
  const builder = new Builder(limits(config), packing);
  const archive = format === 'epub' ? new EbookArchive(bytes, config) : undefined;
  if (archive) await parseEpub(archive, builder, loadPackage);
  else await parseMobi(bytes, format, builder, resourceDir, kindleFontLookup(bytes, builder.lim.entries, builder.lim.text));
  if (builder.media?.items.length) builder.document.media = builder.media.items;
  const result = builder.finish();
  result.document.metadata.sourceSha256 = createHash('sha256').update(bytes).digest('hex');
  return { ...result, bytes, archive };
}
