import { captionedMarker, pictureCaption, previewLabel } from '../office/object-caption.js';
import { previewLabelLines } from '../office/inline-flow.js';
import { inkLabel } from '../office/ink.js';
import { TEXT_COLOR_SOURCE } from '../inline-markup.js';
import { INLINE_COMMENT_LIMIT } from './word-story-reading.js';
import { displayRoute } from '../resource-uri.js';
import { wordSourceOwner, wordEvidencePath } from '../word/word-routes.js';
import { DEFAULT_CONFIG } from '../config.js';
import { DocumentError } from '../errors.js';
import { isStaticImageBackend } from '../office/office-static-image.js';
import { escapeLine } from '../line-escape.js';
import { normalizeWordSoftHyphens } from '../font/unicode-text.js';
import type { LineBlock, TableContinuationContext, TableIR } from '../grid-types.js';
import { codeImpact } from '../reading-semantics.js';
import type { AlertImpact, AlertParams, ImageResource, PublishedResource, ReferenceDto, ResourceAlert } from '../resource-types.js';
import { isImageMediaType } from '../image/image-delivery.js';
import { officeImageCrop } from '../office/office-image-crop.js';
import { wordFigureKey, wordObjectImageRoute } from './word-image-routes.js';
import type { WordGraph, WordObject, WordRepresentation, WordIssue, WordPreviewPlan, WordProjectionOptions, WordSourceMap, WordSourceSpan, WordStory } from './word-types.js';

export const WORD_VIEW_MAX_LINES = Number.MAX_SAFE_INTEGER;
export const DEFAULT_MAX_BYTES = DEFAULT_CONFIG.maxArtifactBytes;
export const WORD_ALERT_LINE_RANGE_CAP = 64;

export const containers = new Set(['run', 'hyperlink', 'link', 'revision', 'insert', 'delete', 'moveTo', 'moveFrom', 'content-control', 'sdt', 'field', 'field-fragment', 'math-container', 'smart-tag', 'custom-xml', 'ruby']);
export const leaves = new Set(['text', 'text-span', 'tab', 'break', 'line-break', 'no-break-hyphen', 'soft-hyphen']);
export const nontext = new Set(['equation', 'symbol', 'picture', 'drawing', 'ole', 'object', 'unresolved', 'altChunk', 'altchunk', 'unknown', 'textbox', 'note-reference', 'comment-reference']);
export const segmentation = new Intl.Segmenter('und', { granularity: 'grapheme' });

export type UriResolver = (route: string) => string;

export type ResourceLink =
  | { kind: 'story'; route: string; uri: string; title: string }
  | { kind: 'unresolved'; route: string; uri: string; title: string }
  | { kind: 'preview'; route: string; dataRoute: string; uri: string; data: string; title: string; diagnostic?: string; saved?: string };

export interface Decoration {
  kind: 'underline' | 'emphasis' | 'strike' | 'highlight' | 'color' | 'bold' | 'italic';
  style: string;
  language?: string;
}

export interface WordProjectedTableCell {
  object: WordObject;
  row: number;
  col: number;
  rowSpan: number;
  colSpan: number;
  continuation: boolean;
  parts: Segment[];
  hasNestedTable: boolean;
  hasText: boolean;
  blocks?: WordProjectedBlock[];
}

export type WordProjectedTableEntry =
  | { kind: 'cell'; cell: WordProjectedTableCell }
  | { kind: 'unsupported'; warning: Segment[]; blocks: WordProjectedBlock[] };

export interface WordProjectedTable {
  object: WordObject;
  cells: WordProjectedTableCell[];
  entries: WordProjectedTableEntry[];
  evidence: TableIR;
  unsupportedChild: boolean;
  ambiguousMerge: boolean;
  hasMerges: boolean;
  hasNestedTable: boolean;
  validGrid: boolean;
  columns: number;
  stack: string[];
}

export interface Segment {
  text: string;
  ids: string[];
  generated?: boolean;
  shapeCaption?: string;
  pictureSign?: import('./word-picture-sign.js').SignFrame & { symbol: string };
  arrow?: { symbol: string; x: number; y: number; length: number };
  floatingShape?: boolean;
  anchoredTo?: string;
  math?: boolean;
  mathDelimiter?: '$' | '$$';
  decorations?: Decoration[];
  script?: 'super' | 'sub';
  scriptGroup?: 'super' | 'sub';
  scriptParts?: Segment[];
  decorationTag?: Decoration & { closing: boolean; preserveWhitespace?: boolean };
  resourceLink?: ResourceLink;
  evidenceRoutes?: string[];
  evidenceUris?: string[];
  hiddenRoute?: string;
  revisionRoutes?: { details: string; review: string };
  structural?: 'heading' | 'list' | 'pagination';
  externalHref?: string;
  literalEscapes?: true;
  tableBlock?: { sourceId: string; ancestors: string[]; table?: WordProjectedTable };
  inlineMarker?: { text: string };
  commentOrdinal?: number;
  diagram?: 'text' | 'mermaid';
  chart?: import('../office/chart-reading.js').ChartMatrixData;
}

export interface WordResourceOccurrence {
  key: string;
  segment: Segment;
}

export type WordListMarker =
  | { kind: 'resolved'; text: string }
  | { kind: 'empty' }
  | { kind: 'unresolved'; segments: Segment[] }
  | { kind: 'fallback-bullet' };

export type WordProjectedBlock =
  | { kind: 'heading'; object: WordObject; level: number; parts: Segment[] }
  | {
    kind: 'list-item';
    object: WordObject;
    listKey: string;
    ordered: boolean;
    start?: number;
    level: number;
    numFmt?: string;
    numberingStatus?: string;
    marker: WordListMarker;
    parts: Segment[];
  }
  | { kind: 'paragraph'; object: WordObject; parts: Segment[] }
  | { kind: 'table'; object: WordObject; table: WordProjectedTable }
  | { kind: 'field-scope'; object: WordObject; paragraphs: Segment[][] }
  | { kind: 'inline'; object: WordObject; parts: Segment[] };

export interface WordProjectedGroup {
  id: string;
  blocks: WordProjectedBlock[];
}

export interface WordProjectedDocument {
  groups: WordProjectedGroup[];
  blocks: WordProjectedBlock[];
  occurrences: WordResourceOccurrence[];
}

export interface KnownLossIndex {
  sources: Set<string>;
  checked: Set<string>;
  unowned: Set<string>;
  complete: boolean;
  all?: Set<string>;
  textKnown?: boolean;
}

export interface Context {
  graph: WordGraph;
  options: WordProjectionOptions;
  objects: Map<string, WordObject>;
  routes: Map<string, WordObject>;
  stories: Map<string, WordStory>;
  shortNotes: Map<string, Segment[] | null>;
  manyComments: boolean;
  issuesByOwner: Map<string, WordIssue[]>;
  knownLossSourceIds: Set<string>;
  structuralRevisionSourceIds: Set<string>;
  representations: Map<string, WordRepresentation>;
  assets: Map<string, PublishedResource>;
  lossEvidence: KnownLossIndex;
  refs: Map<string, ReferenceDto>;
  alerts: Map<string, ResourceAlert>;
  requests: Set<string>;
  alertSources: Map<string, string[]>;
  resourceMarkers: Map<string, Segment>;
  markerOwners: Map<string, Set<string>>;
  portable?: boolean;
  tableContracts: Map<string, Record<string, unknown>>;
  refRoutes: Map<string, string>;
  width: number;
  maxLines: number;
  maxBytes: number;
  fieldScope?: string;
  fieldRange?: WordObject;
  htmlReferences?: (markup: string, uris: readonly string[]) => string;
  drawingGroups?: {
    byDrawingId: Map<string, Map<number, string>>;
    swallowedAnchors: Set<string>;
  };
}

export interface Flow {
  lines: string[];
  lineCount: number;
  spans: WordSourceSpan[];
  blocks: LineBlock[];
  tableContexts: TableContinuationContext[];
  tableRows?: import('../grid-types.js').WorksheetRowRun[];
  generated: WordSourceMap['generated'];
  bytes: number;
  mapOnly?: true;
  referenceLines?: Map<number, string[]>;
}

export interface AlertFacts {
  impact?: AlertImpact;
  count?: number;
  params?: AlertParams;
  source?: string;
  sourceIds?: string[];
}

export function fail(message: string, large = false): never {
  throw new DocumentError(large ? 'DOCUMENT_TOO_LARGE' : 'DOCUMENT_WORKER_PROTOCOL', message,
    { stage: 'project-word', reason: large ? 'word-projection-budget' : 'word-graph-invalid' });
}

export const integer = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value > 0;
export function drawingContent(object: WordObject, ctx: Context) {
  return object.kind === 'drawing' && (!!object.attributes.canvas || !!object.attributes.vectorLayout || !!object.attributes.binaryDiagram
    || (ctx.issuesByOwner.get(object.sourceId) ?? []).some(issue => issue.code === 'DRAWING_CONTENT_UNSUPPORTED'));
}
export const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value);
export function drawingLocatorKey(value: unknown): string | undefined {
  if (typeof value === 'string' && value) return value;
  if (record(value) && typeof value.part === 'string' && Array.isArray(value.nodePath)) {
    return JSON.stringify([value.part, value.nodePath]);
  }
}
export const html = (value: string) => value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');

export function escapeWordText(value: string) {
  return value.split(/\r\n?|\n/u).map(line => escapeLine(line, { keepTab: true, embedded: true })).join('\n');
}

export function omitWordSoftHyphens(text: string): string {
  return normalizeWordSoftHyphens(text);
}

export const RESERVED_START = new RegExp(
  '^(?:\\s*\\[(?:page|slide|sheet|workbook|formula|table|image|floating image|schematic|figure|media|textbox|labels|blank|drawing|diagram|flowchart|comment|footnote|endnote'
  + '|note|small|code|continued|equation|field|list|unresolved|hidden|revision|cell r\\d+c\\d+|cell background)\\b|\\s*#{1,6}\\s)', 'iu',
);

const INLINE_WORD_LOOKALIKE = new RegExp(String.raw`<(?=(?:\/?(?:u|s|mark)\b|\/span\b|span\s+data-(?:emphasis|color)\b)[^>\n]*>)|\[(?=(?:image|floating image|labels|blank|drawing|schematic|\/?textbox|footnote|endnote|comment|field|equation|table|cell background|merge continuation|list number unresolved|hidden|revision)\b[^\]\n]*\])|${TEXT_COLOR_SOURCE}`, 'giu');

export function wordInlineEscapeOffsets(text: string, preserveLeadingBracket: boolean): number[] {
  if (!text.includes('<') && !text.includes('[')) return [];
  const leading = preserveLeadingBracket && RESERVED_START.test(text) ? text.search(/\S/u) : -1;
  return [...text.matchAll(INLINE_WORD_LOOKALIKE)].map(match => match.index).filter(offset => offset !== leading);
}

export function singlePlainWordLine(text: string, width: number): string | undefined {
  if (/[\r\n]/.test(text)) return undefined;
  const line = escapeWordText(omitWordSoftHyphens(text));
  let start = 0;
  let escaped = RESERVED_START.test(line) ? '\\' : '';
  for (const offset of wordInlineEscapeOffsets(line, true)) {
    escaped += `${line.slice(start, offset)}\\`;
    start = offset;
  }
  escaped += line.slice(start);
  if (line.length * 2 > width) return undefined;
  return /\S|\u3000/u.test(line) ? escaped : '';
}

export function buildContext(graph: WordGraph, options: WordProjectionOptions): Context {
  if (!graph || !Array.isArray(graph.objects) || !Array.isArray(graph.stories) || !Array.isArray(graph.representations) || !Array.isArray(graph.issues)) fail('Expected a Word graph.');
  if (!options || typeof options.uri !== 'function') throw new TypeError('Word projection requires a registry URI callback.');
  const width = options.lineWidth ?? 120, maxLines = options.maxLines ?? WORD_VIEW_MAX_LINES, maxBytes = options.maxOutputBytes ?? DEFAULT_MAX_BYTES;
  if (![width, maxLines, maxBytes, options.maxObjects ?? 1000000].every(integer) || width < 20) throw new TypeError('Invalid Word projection limits.');
  if (graph.objects.length > (options.maxObjects ?? 1000000)) fail('Word object count exceeds projection budget.', true);
  const objects = new Map<string, WordObject>(), routes = new Map<string, WordObject>(), representations = new Map<string, WordRepresentation>();
  const lossEvidence: KnownLossIndex = { sources: new Set(), checked: new Set(), unowned: new Set(), complete: false };
  for (const object of graph.objects) {
    if (!object || typeof object.sourceId !== 'string' || !object.sourceId || objects.has(object.sourceId) || typeof object.kind !== 'string' || typeof object.route !== 'string'
      || !/^[A-Za-z0-9_./-]+$/.test(object.route) || /^\/|\/$|\/\/|(?:^|\/)\.{1,2}(?:\/|$)/.test(object.route) || routes.has(object.route)
      || !Array.isArray(object.childIds) || !Array.isArray(object.representationIds) || !Array.isArray(object.issueIds) || !record(object.attributes) || !record(object.locator)) fail('Invalid or duplicate Word source identity/route.');
    objects.set(object.sourceId, object); routes.set(object.route, object);
  }
  const owned = new Set<string>();
  for (const object of graph.objects) {
    if (object.kind === 'drawing' || object.kind === 'object' || object.kind === 'ole') {
      const key = wordFigureKey(object);
      if (!routes.has(key)) routes.set(key, object);
    }
    for (const id of object.childIds) {
      const child = objects.get(id);
      if (!child || child.parentId !== object.sourceId || owned.has(id)) fail('Word child identity is missing, duplicated, or belongs to another parent.');
      owned.add(id);
    }
    if (object.kind === 'field' && object.attributes.continuationSourceIds !== undefined) {
      if (!Array.isArray(object.attributes.continuationSourceIds)) fail('Invalid field continuation index.');
      const continuations = new Set<string>();
      for (const id of object.attributes.continuationSourceIds) {
        const fragment = typeof id === 'string' ? objects.get(id) : undefined;
        if (!fragment || fragment.kind !== 'field-fragment' || fragment.storyId !== object.storyId || fragment.attributes.fieldId !== object.sourceId || continuations.has(id)) fail('Invalid or duplicate field continuation source.');
        continuations.add(id);
      }
      const pieces = new Set([object.sourceId, ...continuations]);
      for (const id of pieces) {
        let ancestor: WordObject | undefined = objects.get(id);
        const path = new Set<string>();
        while (ancestor) {
          if (ancestor.sourceId !== id && pieces.has(ancestor.sourceId) || path.has(ancestor.sourceId) || path.size >= 128) fail('Field continuation has duplicated or cyclic source ownership.');
          path.add(ancestor.sourceId);
          ancestor = ancestor.parentId ? objects.get(ancestor.parentId) : undefined;
        }
      }
    }
  }
  for (const representation of graph.representations) {
    if (!representation || typeof representation.id !== 'string' || representations.has(representation.id)) fail('Invalid or duplicate Word representation identity.');
    const owner = representation.ownerId ?? representation.sourceId;
    if (!owner || !objects.has(owner)) fail('Word representation has no source owner.');
    representations.set(representation.id, representation);
    if (representation.correctness === 'known-error') lossEvidence.sources.add(owner);
  }
  const stories = new Map<string, WordStory>();
  let comments = 0;
  for (const story of graph.stories) {
    if (!story || typeof story.id !== 'string' || stories.has(story.id) || typeof story.route !== 'string' || !Array.isArray(story.rootIds)) fail('Invalid Word story.');
    stories.set(story.id, story);
    if (story.kind === 'comment') comments++;
    for (const id of story.rootIds) {
      const root = objects.get(id);
      if (!root || root.storyId !== story.id || root.parentId !== null || owned.has(id)) fail('Word story root has no matching unique source object.');
      owned.add(id);
    }
  }
  for (const object of graph.objects) {
    if (!stories.has(object.storyId)) fail('Word object has no matching story.');
    for (const id of object.representationIds) {
      const representation = representations.get(id);
      if (!representation || (representation.ownerId ?? representation.sourceId) !== object.sourceId) fail('Word representation does not belong to its referenced source object.');
    }
  }
  const settled = new Set<string>(), path = new Set<string>();
  for (const object of graph.objects) {
    if (!owned.has(object.sourceId)) fail('Word source object has no source-order occurrence.');
    if (settled.has(object.sourceId)) continue;
    if (object.parentId === null || settled.has(object.parentId)) {
      settled.add(object.sourceId);
      continue;
    }
    let item: WordObject | undefined = object;
    while (item && !settled.has(item.sourceId)) {
      if (path.has(item.sourceId) || path.size >= 128) fail('Word graph ancestry is cyclic or too deep.');
      path.add(item.sourceId);
      if (item.parentId !== null && !objects.has(item.parentId)) fail('Word source object has a missing parent.');
      item = item.parentId === null ? undefined : objects.get(item.parentId);
    }
    for (const id of path) settled.add(id);
    path.clear();
  }
  const issuesByOwner = new Map<string, WordIssue[]>(), knownLossSourceIds = new Set<string>(), structuralRevisionSourceIds = new Set<string>();
  for (const issue of graph.issues) {
    const owner = issue.sourceId ?? issue.ownerId;
    if (issue.knownLoss === true) {
      if (owner) lossEvidence.sources.add(owner); else lossEvidence.unowned.add(`issue:${issue.id}`);
    }
    if (typeof owner === 'string') {
      const list = issuesByOwner.get(owner);
      if (list) list.push(issue); else issuesByOwner.set(owner, [issue]);
    }
    if (typeof issue.sourceId === 'string') {
      if (issue.knownLoss === true) knownLossSourceIds.add(issue.sourceId);
      if (issue.code === 'STRUCTURAL_REVISION_UNSUPPORTED') structuralRevisionSourceIds.add(issue.sourceId);
    }
  }
  return {
    graph, options, objects, routes, stories, manyComments: comments > INLINE_COMMENT_LIMIT, shortNotes: new Map(), representations, lossEvidence, issuesByOwner,
    knownLossSourceIds, structuralRevisionSourceIds, assets: new Map(options.resources ?? []), refs: new Map(),
    refRoutes: new Map(), markerOwners: new Map(), alerts: new Map(), alertSources: new Map(), requests: new Set(),
    resourceMarkers: new Map(), tableContracts: new Map(), width, maxLines, maxBytes,
  };
}

export function reps(object: WordObject, ctx: Context) { return object.representationIds.map(id => ctx.representations.get(id)!); }

export function content(rep: WordRepresentation) {
  if (typeof rep.text === 'string') return rep.text;
  if (typeof rep.latex === 'string') return rep.latex;
  if (record(rep.content)) return typeof rep.content.text === 'string' ? rep.content.text : typeof rep.content.latex === 'string' ? rep.content.latex : undefined;
  return undefined;
}

export function isAdmittedWordRepresentation(rep: WordRepresentation) {
  return (rep.execution ?? rep.status) === 'ready' && rep.admission === 'accepted' && rep.correctness !== 'known-error';
}

export function reading(object: WordObject, ctx: Context) {
  return reps(object, ctx).find(rep => isAdmittedWordRepresentation(rep) && content(rep) !== undefined
    && (rep.role === 'reading' || rep.role === undefined && ['text', 'latex', 'symbol', 'reading'].includes(rep.kind ?? '')));
}

function storedPreview(artifact: Record<string, unknown>): Pick<ImageResource, 'artifact' | 'imageHash'> | undefined {
  const path = artifact.path;
  if (typeof path !== 'string' || !/^[a-f0-9]{64}\.(?:png|jpe?g|webp|gif)$/i.test(path)) return undefined;
  return { artifact: path, imageHash: typeof artifact.sha256 === 'string' ? artifact.sha256 : path.split('.')[0] };
}

function plannedPreview(artifact: Record<string, unknown>): WordPreviewPlan | undefined {
  const source = artifact.source, bytes = artifact.sourceBytes, sha256 = artifact.sourceSha256;
  if (!record(source) || !isStaticImageBackend(source.backend) || !integer(bytes) || typeof sha256 !== 'string') return undefined;
  const crop = artifact.crop === undefined ? undefined : Array.isArray(artifact.crop) ? officeImageCrop(artifact.crop) : null;
  const fillRect = artifact.fillRect === undefined ? undefined : Array.isArray(artifact.fillRect) ? officeImageCrop(artifact.fillRect) : null;
  if (crop === null || fillRect === null) return undefined;
  const plan = {
    backend: source.backend, bytes, sha256, ...(crop && { crop }), ...(fillRect && { fillRect }),
    ...(!crop && !fillRect && isImageMediaType(artifact.originalMediaType) && { originalMediaType: artifact.originalMediaType }),
  };
  if (typeof source.part === 'string') return { ...plan, part: source.part };
  return typeof source.field === 'string' ? { ...plan, field: source.field } : undefined;
}

export function previewAsset(object: WordObject, ctx: Context): PublishedResource | undefined {
  const route = wordObjectImageRoute(object), existing = ctx.assets.get(route);
  if (existing?.type === 'image' && (existing.artifact || existing.wordPreview)) return existing;
  for (const rep of reps(object, ctx)) {
    const artifact = rep.artifact;
    if (!isAdmittedWordRepresentation(rep) || !artifact || !(rep.kind === 'static-image' || rep.role === 'preview')) continue;
    const width = artifact.width ?? object.attributes.width, height = artifact.height ?? object.attributes.height;
    if (!integer(width) || !integer(height)) continue;
    const stored = storedPreview(artifact), planned = stored ? undefined : plannedPreview(artifact);
    if (!stored && !planned) continue;
    const asset: PublishedResource = {
      type: 'image', selection: object.route, evidenceKind: 'embedded-asset', route,
      metadata: { width, height, renderer: 'word-saved-preview' }, ...(stored ?? { wordPreview: planned }),
    };
    ctx.assets.set(route, asset);
    return asset;
  }
  return undefined;
}

export function ref(ctx: Context, route: string, label: string, kind = 'word-resource') {
  const uri = ctx.options.uri(route);
  ctx.refRoutes.set(uri, route);
  if (typeof uri !== 'string' || !uri) fail('URI callback returned an invalid address.');
  const referenceKind = ['text', 'grid', 'image', 'data', 'diagnostics'].includes(kind) ? kind
    : ['coverage', 'source'].includes(kind) ? 'data' : kind === 'issues' ? 'diagnostics' : 'text';
  ctx.refs.set(uri, { status: 'available', uri, reason: null, label: escapeWordText(label), kind: referenceKind });
  return uri;
}

export function alert(ctx: Context, code: string, message: string, severity = 'warning', facts: AlertFacts = {}) {
  const key = `${code}:${facts.source ?? ''}:${message}`;
  const { sourceIds, ...stored } = facts;
  const impact = stored.impact ?? codeImpact(code);
  ctx.alerts.set(key, { code, message: escapeWordText(message), severity, ...stored, ...(impact ? { impact } : {}) });
  if (sourceIds?.length) ctx.alertSources.set(key, sourceIds);
}

export function markerRef(ctx: Context, owner: WordObject, route: string, label: string, kind: string) {
  const uri = ref(ctx, route, label, kind);
  const owners = ctx.markerOwners.get(uri) ?? new Set<string>();
  owners.add(owner.sourceId);
  ctx.markerOwners.set(uri, owners);
  return uri;
}

function unresolvedKind(object: WordObject, ctx: Context) {
  switch (object.kind) {
    case 'picture': case 'ole': case 'object': {
      const floating = record(object.attributes.layout) && object.attributes.layout.kind === 'floating';
      const convertedEmpty = (ctx.issuesByOwner.get(object.sourceId) ?? []).some(issue =>
        issue.code === 'STATIC_IMAGE_UNAVAILABLE' && record(issue.details) && issue.details.failureReason === 'normalized-empty-image');
      return `${floating ? 'floating image' : 'image'} unavailable${convertedEmpty ? ' after DOC conversion' : ''}`;
    }
    case 'drawing': return 'drawing not rendered';
    case 'table': return 'unresolved table';
    case 'note': return 'unresolved note';
    case 'textbox': return 'unresolved text box';
    case 'unresolved': return (ctx.issuesByOwner.get(object.sourceId) ?? []).some(issue =>
      issue.code === 'DRAWING_CONTENT_UNSUPPORTED') ? 'drawing not rendered' : 'unresolved';
    case 'equation': return 'equation unreadable';
    case 'field': return object.attributes.resultStatus === 'missing' ? 'field result missing' : 'field incomplete';
    default: return 'unresolved';
  }
}

export function marker(object: WordObject, ctx: Context, message: string, label?: string): Segment[] {
  const route = wordEvidencePath(object.route);
  const uri = markerRef(ctx, object, route, `${object.kind} details`, 'data');
  ctx.requests.add(object.sourceId);
  const segment: Segment = {
    text: label ?? captionedMarker(unresolvedKind(object, ctx) + ' · issues.txt',
      object.kind === 'picture' ? pictureCaption(object.attributes) : undefined, ctx.width),
    ids: [object.sourceId],
    generated: true,
    resourceLink: { kind: 'unresolved', route, uri, title: escapeWordText(message) },
  };
  ctx.resourceMarkers.set(route, segment);
  return [segment];
}

export function previewSegments(object: WordObject, ctx: Context, diagnostic?: { message: string; formula: boolean }): Segment[] {
  const route = wordObjectImageRoute(object);
  const dataRoute = wordEvidencePath(object.route);
  const uri = markerRef(ctx, object, route, 'Saved source preview', 'image');
  const data = markerRef(ctx, object, dataRoute, 'Object details', 'data');
  const labels = object.attributes.previewLabels;
  const rows = record(labels) && Array.isArray(labels.lines) && labels.lines.every(s => typeof s === 'string')
    ? labels.lines as string[] : [];
  const caption = pictureCaption(object.attributes) ?? (rows.length ? { kind: 'labels' as const, text: rows.join(' / ') } : undefined);
  const ink = object.attributes.ink;
  const strokes = record(ink) && typeof ink.traces === 'number' ? ' · ' + inkLabel(ink.traces) : '';
  const saved = diagnostic?.formula ? undefined : previewLabel(object.attributes.previewName);
  const notice = diagnostic?.formula ? '; formula conversion incomplete' : saved ? ' · ' + saved : (diagnostic ? '; embedded object interpretation incomplete' : '');
  if (diagnostic) ctx.requests.add(object.sourceId);
  const floating = record(object.attributes.layout) && object.attributes.layout.kind === 'floating';
  const head = `${floating ? 'floating image' : 'image'} ${displayRoute(route, 'read_image')}${strokes}`;
  let name = head + notice;
  if (!ctx.portable && saved && name.length + 2 > ctx.width) {
    const short = name.replace(/ preview$/u, '');
    name = short.length + 2 <= ctx.width ? short : head;
  }
  const separate = !ctx.portable && caption?.kind === 'labels' && captionedMarker(name, caption).length > ctx.width;
  const segment: Segment = {
    text: captionedMarker(name, separate ? undefined : caption, ctx.portable && saved ? Infinity : ctx.width),
    ids: [object.sourceId],
    generated: true,
    resourceLink: {
      kind: 'preview', route, dataRoute, uri, data, title: caption?.text ?? saved ?? `${object.kind} ${displayRoute(route, 'read_image')}`,
      ...(saved ? { saved } : diagnostic ? { diagnostic: escapeWordText(diagnostic.message) } : {}),
    },
  };
  ctx.resourceMarkers.set(route, segment);
  if (!separate) return [segment];
  const detail = previewLabelLines(rows, ctx.width).join('\n');
  return [segment, { ids: segment.ids, text: '\n' + detail + '\n', generated: true }];
}

export function resolveLink(link: ResourceLink, uri?: UriResolver) {
  if (!uri) return link;
  if (link.kind !== 'preview') return { ...link, uri: uri(link.route) };
  return {
    ...link,
    uri: uri(link.route),
    data: uri(link.dataRoute),
  };
}

export function resourceLinkUris(link: ResourceLink, uri?: UriResolver): string[] {
  const resolved = resolveLink(link, uri);
  return resolved.kind === 'preview' ? [resolved.uri, resolved.data] : [resolved.uri];
}

export function resolveSegmentText(segment: Segment, ctx: Context, uri?: UriResolver): string {
  if (!uri) return segment.text;
  if (segment.hiddenRoute && ctx.portable) return `[Hidden content: ${escapeWordText(uri(segment.hiddenRoute))}]`;
  if (segment.revisionRoutes && ctx.portable) {
    return `[结构修订未完整解释; Details: ${uri(segment.revisionRoutes.details)}; Review: ${uri(segment.revisionRoutes.review)}] `;
  }
  return segment.text;
}

export function isFormulaIssue(code: string): boolean {
  return /^(?:MTEF_|OMML_|AXMATH_|MATH_|EQ_FIELD_|DOC_(?:FIELD|STORAGE)_MATH_|EMBEDDED_MATH_)/u.test(code);
}

export function conversionReasons(object: WordObject, ctx: Context, includeStaticImageFailure = true): string[] {
  const embedded = object.attributes.embeddedMath;
  const reasons: string[] = [];
  if (Array.isArray(embedded)) for (const entry of embedded) {
    if (!record(entry)) continue;
    const provenance = record(entry.provenance) ? entry.provenance : {};
    const location = [entry.part, provenance.stream].filter(value => typeof value === 'string').join(' / ');
    const diagnostics = Array.isArray(entry.diagnostics) ? entry.diagnostics.filter(record) : [];
    if (typeof entry.message === 'string') diagnostics.push(entry);
    for (const diagnostic of diagnostics) {
      const offset = typeof diagnostic.offset === 'number' ? `${provenance.stream === 'Equation Native' ? 'MTEF' : 'decoder'} byte ${diagnostic.offset}` : '';
      const streamOffset = typeof diagnostic.streamOffset === 'number' ? `${String(provenance.stream ?? 'stream')} byte ${diagnostic.streamOffset}` : '';
      reasons.push(`${String(diagnostic.code ?? 'CONVERSION_PARTIAL')}: ${String(diagnostic.message ?? 'Uninterpreted source')}${offset || streamOffset ? ` (${[offset, streamOffset].filter(Boolean).join('; ')})` : ''}${location ? `; source: ${location}` : ''}`);
    }
  }
  if (!reasons.length) for (const issue of ctx.issuesByOwner.get(object.sourceId) ?? []) {
    if (isFormulaIssue(issue.code) || issue.code.includes('EMBEDDED_') || includeStaticImageFailure && issue.code === 'STATIC_IMAGE_UNAVAILABLE') {
      reasons.push(`${issue.code}: ${issue.message}`);
    }
  }
  if (!reasons.length && reps(object, ctx).some(rep => rep.correctness === 'known-error')) {
    reasons.push('Known-error conversion retained as source evidence.');
  }
  return [...new Set(reasons)];
}

export function isWordStyleHidden(style: unknown): boolean {
  return Boolean(record(style) && (style.hidden || style.webHidden || style.specVanish));
}

export function wordHiddenKind(object: WordObject): string | undefined {
  const { revision, style, nodeKind, hidden } = object.attributes;
  const rev = record(revision) ? revision.kind : typeof revision === 'string' ? revision : undefined;
  if (rev === 'del' || rev === 'moveFrom' || nodeKind === 'delText') return String(rev ?? 'del');
  if (record(style)) {
    if (style.specVanish) return 'specVanish';
    if (style.webHidden) return 'webHidden';
    if (style.hidden) return 'vanish';
  }
  if (hidden === true) return object.kind === 'picture' || object.kind === 'drawing' ? 'hidden-drawing' : 'hidden';
  return undefined;
}

export function reviewObject(object: WordObject) {
  const { revision, style, nodeKind, hidden } = object.attributes;
  return !!revision || nodeKind === 'delText' || hidden === true || isWordStyleHidden(style);
}

export function wordHiddenSummary(objects: readonly WordObject[]): { count: number; summary?: string } {
  let hiddenText = 0, hiddenDrawings = 0, deletedRevisions = 0, insertions = 0;
  for (const object of objects) {
    const { revision, style, nodeKind, hidden } = object.attributes;
    const rev = record(revision) ? revision.kind : typeof revision === 'string' ? revision : undefined;
    if (rev === 'del' || rev === 'moveFrom' || nodeKind === 'delText') {
      deletedRevisions++;
    } else if (rev === 'ins' || rev === 'moveTo') {
      insertions++;
    } else if (hidden === true && ['picture', 'drawing', 'object', 'textbox'].includes(object.kind)) {
      hiddenDrawings++;
    } else if (hidden === true || isWordStyleHidden(style)) {
      hiddenText++;
    }
  }
  const count = hiddenText + hiddenDrawings + deletedRevisions + insertions;
  if (!count) return { count: 0 };
  const parts: string[] = [];
  if (hiddenText) parts.push(`${hiddenText} hidden text${hiddenText === 1 ? '' : 's'}`);
  if (hiddenDrawings) parts.push(`${hiddenDrawings} hidden drawing${hiddenDrawings === 1 ? '' : 's'}`);
  if (deletedRevisions) parts.push(`${deletedRevisions} deleted revision${deletedRevisions === 1 ? '' : 's'}`);
  if (insertions) parts.push(`${insertions} tracked insertion${insertions === 1 ? '' : 's'}`);
  return { count, summary: parts.join(', ') };
}

export function excluded(object: WordObject) { return object.attributes.excludedFromDefault === true || object.attributes.disposition === 'excluded'; }

// An SDT can be a structural wrapper around a TOC, pagination, or another
// control. Only a value-bearing control participates in form navigation.
export function wordFormValue(object: WordObject) {
  const attrs = object.attributes;
  const control = object.kind === 'content-control' ? attrs.control
    : object.kind === 'field' && (attrs.resultStatus === 'saved' || attrs.resultStatus === 'form-field') ? attrs.formField : undefined;
  return record(control) && !excluded(object) ? control : undefined;
}

export function paragraphSemantics(object: WordObject) {
  return wordParagraphSemantics(object.attributes);
}

export function hasHeading(parts: readonly Segment[], object: WordObject): boolean {
  return parts.some(part => part.structural === 'heading' && part.ids.at(-1) === object.sourceId);
}

export function wordParagraphSemantics(attr: Record<string, unknown>) {
  const style = record(attr.style) ? attr.style : attr;
  const outlineValue = attr.outlineLvl ?? style.outlineLvl;
  const outline = outlineValue === undefined || outlineValue === null ? NaN : Number(outlineValue);
  const styles = [style.styleName, ...(Array.isArray(style.styleNames) ? style.styleNames : []), style.styleId, ...(Array.isArray(style.styleChain) ? [...style.styleChain].reverse() : [])].map(value => String(value ?? ''));
  const named = styles.map(value => /^(?:Heading|标题)\s*([1-9])$/i.exec(value)).find(value => value);
  const heading = Number.isInteger(outline) ? outline >= 0 && outline <= 8 ? Math.min(6, outline + 1) : undefined
    : named ? Math.min(6, Number(named[1])) : styles.some(value => /^Title$/i.test(value)) ? 1 : styles.some(value => /^Subtitle$/i.test(value)) ? 2 : undefined;
  const numbering = record(attr.numbering) ? attr.numbering : record(style.numbering) ? style.numbering : undefined;
  const level = numbering ? Math.min(8, Math.max(0, Number(numbering.ilvl) || 0)) : 0;
  return { heading, numbering, level };
}

export function wordRunScript(style: Record<string, unknown>) {
  return ['superscript', 'super'].includes(String(style.vertAlign)) ? 'super'
    : ['subscript', 'sub'].includes(String(style.vertAlign)) ? 'sub' : undefined;
}

function wordRunColor(value: unknown, portable: boolean): string | undefined {
  if (typeof value !== 'string') return undefined;
  const cleaned = value.trim().replace(/^#/u, '').toUpperCase();
  if (!/^[0-9A-F]{6}$/u.test(cleaned)) return undefined;
  const r = parseInt(cleaned.slice(0, 2), 16);
  const g = parseInt(cleaned.slice(2, 4), 16);
  const b = parseInt(cleaned.slice(4, 6), 16);
  if (!portable && Math.max(r, g, b) - Math.min(r, g, b) < 28) return undefined;
  return `#${cleaned}`;
}

export function wordRunDecorations(style: Record<string, unknown>, portable = false): Decoration[] {
  const decorations: Decoration[] = [];
  if (typeof style.underline === 'string') {
    const val = style.underline.trim();
    if (val && !['none', '0', 'false', 'off'].includes(val)) {
      decorations.push({ kind: 'underline', style: escapeWordText(val) });
    }
  }
  if (typeof style.emphasisMark === 'string') {
    const val = style.emphasisMark.trim();
    if (val && !['none', '0', 'false', 'off'].includes(val)) {
      const language = record(style.languages) ? style.languages.eastAsia ?? style.languages.val : style.lang;
      decorations.push({ kind: 'emphasis', style: escapeWordText(val), ...(typeof language === 'string' ? { language } : {}) });
    }
  }
  if (style.dstrike === true) decorations.push({ kind: 'strike', style: 'double' });
  else if (style.strike === true) decorations.push({ kind: 'strike', style: 'single' });
  if (typeof style.highlight === 'string') {
    const val = style.highlight.trim();
    if (val && !['none', '0', 'false', 'off'].includes(val)) {
      decorations.push({ kind: 'highlight', style: escapeWordText(val) });
    }
  }
  const color = wordRunColor(style.color, portable);
  if (color) {
    decorations.push({ kind: 'color', style: color });
  }
  if (portable) {
    if (style.b === true) decorations.push({ kind: 'bold', style: 'bold' });
    if (style.i === true) decorations.push({ kind: 'italic', style: 'italic' });
  }
  return decorations;
}

export function fieldPieces(object: WordObject, ctx: Context): WordObject[] {
  return [object, ...(Array.isArray(object.attributes.continuationSourceIds)
    ? object.attributes.continuationSourceIds.map(id => ctx.objects.get(String(id))!) : [])];
}

export function fieldContainsSource(field: WordObject, object: WordObject) {
  const span = field.attributes.sourceSpan;
  if (!record(span) || !record(span.start) || !record(span.end) || !Array.isArray(span.start.nodePath) || !Array.isArray(span.end.nodePath)) return true;
  if (object.storyId !== field.storyId) return true;
  const first = span.start.nodePath as number[], last = span.end.nodePath as number[], path = object.locator.nodePath;
  if (!Array.isArray(path) || object.locator.part !== span.start.part || object.locator.part !== span.end.part) return false;
  const compare = (a: number[], b: number[]) => { for (let i = 0; i < Math.min(a.length, b.length); i++) if (a[i] !== b[i]) return a[i]! - b[i]!; return a.length - b.length; };
  return compare(first, path as number[]) <= 0 && compare(path as number[], last) <= 0;
}

export function rootIds(ctx: Context) {
  const ids = ctx.graph.stories.filter(story => story.kind === 'body').flatMap(story => story.rootIds);
  const anchored = new Set(ctx.graph.objects.flatMap(object => typeof object.attributes.storyRef === 'string' ? [object.attributes.storyRef] : []));
  for (const story of ctx.graph.stories) if (story.kind === 'textbox' && story.attributes?.outsideBody !== true && !anchored.has(story.id)
    && !(typeof story.attributes?.anchorId === 'string' && ctx.objects.has(story.attributes.anchorId))
    && (ctx.options.review || story.attributes?.excludedFromDefault !== true && story.attributes?.excluded !== true)) ids.push(...story.rootIds);
  return ids;
}

export function scopeIds(route: string, ctx: Context): string[] | null {
  if (['', 'reading.txt', 'meta/ir.json', 'all/reading.txt'].includes(route)) return rootIds(ctx);
  if (!route.endsWith('/reading.txt') && !route.endsWith('/table.html')) return null;
  const base = wordSourceOwner(route);
  const story = ctx.graph.stories.find(item => item.route === base);
  if (story) return story.rootIds;
  const object = ctx.routes.get(base);
  if (object?.kind === 'field') ctx.fieldScope = object.sourceId;
  return object ? [object.sourceId] : null;
}

export function newFlow(mapOnly?: true): Flow {
  return { lines: [], lineCount: 0, spans: [], blocks: [], tableContexts: [], generated: [], bytes: 0, mapOnly };
}

export function visualOnly(object: WordObject, ctx: Context) {
  const rep = reading(object, ctx);
  return !excluded(object) && object.attributes.disposition !== 'metadata'
    && ['picture', 'object', 'ole'].includes(object.kind) && !(rep && content(rep)?.trim());
}

export function tableCells(object: WordObject, ctx: Context) {
  const result: WordObject[] = [];
  const walk = (item: WordObject, depth: number) => {
    if (depth > DEFAULT_CONFIG.maxNestingDepth) fail('Word table nesting exceeds budget.');
    for (const id of item.childIds) {
      const child = ctx.objects.get(id)!;
      if (child.kind === 'cell') result.push(child);
      else if (child.kind !== 'table') walk(child, depth + 1);
    }
  };
  walk(object, 0);
  return result;
}

export function isMergeContinuation(attr: Record<string, unknown>): boolean {
  return ['continue', 'continuation', 'vMerge-continue'].includes(String(attr.merge));
}

export function hasUnsupportedTableChild(item: WordObject, ctx: Context): boolean {
  return item.childIds.some(id => {
    const child = ctx.objects.get(id)!;
    return child.kind === 'row' ? hasUnsupportedTableChild(child, ctx) : child.kind !== 'cell';
  });
}

export function resourceMarkerNote(segment: Segment): string | undefined {
  const link = segment.resourceLink;
  if (!link) return undefined;
  return link.kind === 'unresolved' ? link.title : link.kind === 'preview' ? link.diagnostic : undefined;
}
