import { DocumentError } from './errors.js';
import { isStaticImageBackend } from './office-static-image.js';
import { jsonLines } from './resource-payloads.js';
import { JsonArray } from './virtual-json-lines.js';
import { escapeLine } from './line-escape.js';
import displayWidth from 'string-width';
import { quoteCell, tableCellRecord, type AtomicTextRange } from './cell-records.js';
import { pipeReadingCell, renderTableRecords, tableVisibleText, type TableRecordCell } from './table-records.js';
import type { LineBlock, Rectangle, TableIR } from './grid-types.js';
import { markdownTableCell, markdownTableRow, markdownTableSeparator, tableVisualWarnings, TABLE_MARKDOWN_CONTRACT, TABLE_GRID_CONTRACT } from './table-semantics.js';
import { codeImpact, emptyReadingImpact } from './reading-semantics.js';
import { lineRange, mergeRanges } from './reading-facts.js';
import type { AlertImpact, ImageResource, LineRange, PublishedResource, ReferenceDto, ResourceAlert, ResourceReference, TextResource } from './resource-types.js';
import { isImageMediaType } from './image-delivery.js';
import { officeImageCrop } from './office-image-crop.js';
import { hasSourceXml } from './word-source-xml.js';
import type { WordEvidenceRoute, WordGraph, WordMetadataHead, WordObject, WordRepresentation, WordIssue, WordPreviewPlan, WordProjectionOptions, WordProjection, WordSourceMap, WordSourceSpan, WordPortableProjection, WordStory } from './word-types.js';

export type { WordGraph, WordObject, WordRepresentation, WordProjectionOptions, WordProjection } from './word-types.js';
export const WORD_PROJECTION_VERSION = 'word-projection-v1';
const containers = new Set(['run', 'hyperlink', 'link', 'revision', 'insert', 'delete', 'moveTo', 'moveFrom', 'content-control', 'sdt', 'field', 'field-fragment', 'math-container', 'smart-tag', 'custom-xml', 'ruby']);
const leaves = new Set(['text', 'text-span', 'tab', 'break', 'line-break', 'no-break-hyphen', 'soft-hyphen']);
const nontext = new Set(['equation', 'symbol', 'picture', 'ole', 'object', 'opaque', 'altChunk', 'altchunk', 'unknown', 'textbox', 'note-reference', 'comment-reference']);
const segmentation = new Intl.Segmenter('und', { granularity: 'grapheme' });
type ResourceLink = {kind: 'story'; uri: string; title: string} |
  {kind: 'unresolved' | 'preview'; uri: string; data: string; title: string; diagnostic?: string; recovery?: string};
interface Decoration {kind: 'underline' | 'emphasis' | 'strike' | 'highlight'; style: string; language?: string}
interface Segment { text: string; ids: string[]; generated?: boolean; anchoredTo?: string; math?: boolean; mathDelimiter?: '$' | '$$'; decorations?: Decoration[]; script?: 'super' | 'sub'; scriptGroup?: 'super' | 'sub'; scriptParts?: Segment[];
  decorationTag?: Decoration & {closing: boolean; preserveWhitespace?: boolean}; resourceLink?: ResourceLink; evidenceUris?: string[];
  structural?: 'heading' | 'list'; tableBlock?: {sourceId: string; ancestors: string[]};
  inlineMarker?: { text: string } }
interface KnownLossIndex {
  sources: Set<string>; checked: Set<string>; unowned: Set<string>; complete: boolean;
  all?: Set<string>; textKnown?: boolean;
}
interface Context {
  graph: WordGraph; options: WordProjectionOptions; objects: Map<string, WordObject>; routes: Map<string, WordObject>;
  stories: Map<string, WordStory>; shortNotes: Map<string, Segment[] | null>;
  issuesByOwner: Map<string, WordIssue[]>; knownLossSourceIds: Set<string>; structuralRevisionSourceIds: Set<string>;
  representations: Map<string, WordRepresentation>; assets: Map<string, PublishedResource>;
  lossEvidence: KnownLossIndex;
  refs: Map<string, ReferenceDto>; alerts: Map<string, ResourceAlert>; requests: Set<string>;
  alertSources: Map<string, string[]>;
  resourceMarkers: Map<string, Segment>;
  markerOwners: Map<string, Set<string>>;
  portable?: boolean;
  tableContracts: Map<string, Record<string, unknown>>;
  refRoutes: Map<string,string>;
  width: number; maxLines: number; maxBytes: number;
  fieldScope?: string;
  fieldRange?: WordObject;
  htmlReferences?: (markup: string, uris: readonly string[]) => string;
}
interface Flow { lines: string[]; lineCount: number; spans: WordSourceSpan[]; blocks: LineBlock[]; generated: WordSourceMap['generated']; bytes: number;
  mapOnly?: true;
  referenceLines?: Map<number, string[]> }

function fail(message: string, large = false): never {
  throw new DocumentError(large ? 'DOCUMENT_TOO_LARGE' : 'DOCUMENT_WORKER_PROTOCOL', message,
    { stage: 'project-word', reason: large ? 'word-projection-budget' : 'word-graph-invalid' });
}
const integer = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value > 0;
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value);
const html = (value: string) => value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
export function escapeWordText(value: string) {
  return value.split(/\r\n?|\n/u).map(line => escapeLine(line, { keepTab: true, embedded: true })).join('\n');
}
export const WORD_VIEW_MAX_LINES = 1_000_000;
const DEFAULT_MAX_BYTES = 128 * 1024 * 1024;
function context(graph: WordGraph, options: WordProjectionOptions): Context {
  if (!graph || graph.schemaVersion !== 'word-graph-v1' || !Array.isArray(graph.objects) || !Array.isArray(graph.stories) || !Array.isArray(graph.representations) || !Array.isArray(graph.issues)) fail('Expected word-graph-v1.');
  if (!options || typeof options.uri !== 'function') throw new TypeError('Word projection requires a registry URI callback.');
  const width = options.lineWidth ?? 120, maxLines = options.maxLines ?? WORD_VIEW_MAX_LINES, maxBytes = options.maxOutputBytes ?? DEFAULT_MAX_BYTES;
  if (![width, maxLines, maxBytes, options.maxObjects ?? 1000000].every(integer) || width < 20) throw new TypeError('Invalid Word projection limits.');
  if (graph.objects.length > (options.maxObjects ?? 1000000)) fail('Word object count exceeds projection budget.', true);
  const objects = new Map<string, WordObject>(), routes = new Map<string, WordObject>(), representations = new Map<string, WordRepresentation>();
  const lossEvidence: KnownLossIndex = {sources:new Set(),checked:new Set(),unowned:new Set(),complete:false};
  for (const object of graph.objects) {
    if (!object || typeof object.sourceId !== 'string' || !object.sourceId || objects.has(object.sourceId) || typeof object.kind !== 'string' || typeof object.route !== 'string'
      || !object.route || !/^[A-Za-z0-9_./-]+$/.test(object.route) || object.route.split('/').some(s => !s || s === '.' || s === '..') || routes.has(object.route)
      || !Array.isArray(object.childIds) || !Array.isArray(object.representationIds) || !Array.isArray(object.issueIds) || !record(object.attributes) || !record(object.locator)) fail('Invalid or duplicate Word source identity/route.');
    objects.set(object.sourceId, object); routes.set(object.route, object);
  }
  for (const object of graph.objects) {
    const seen = new Set<string>();
    for (const id of object.childIds) {
      const child = objects.get(id);
      if (!child || child.parentId !== object.sourceId || seen.has(id)) fail('Word child identity is missing, duplicated, or belongs to another parent.');
      seen.add(id);
    }
    if (object.kind === 'field' && object.attributes.continuationSourceIds !== undefined) {
      if (!Array.isArray(object.attributes.continuationSourceIds)) fail('Invalid field continuation index.');
      const continuations = new Set<string>();
      for (const id of object.attributes.continuationSourceIds) {
        const fragment = typeof id === 'string' ? objects.get(id) : undefined;
        if (!fragment || fragment.kind !== 'field-fragment' || fragment.storyId !== object.storyId || fragment.attributes.fieldId !== object.sourceId || continuations.has(id)) fail('Invalid or duplicate field continuation source.');
        continuations.add(id);
      }
      const pieces = new Set([object.sourceId,...continuations]);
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
  for (const story of graph.stories) {
    if (!story || typeof story.id !== 'string' || stories.has(story.id) || typeof story.route !== 'string' || !Array.isArray(story.rootIds)) fail('Invalid Word story.');
    stories.set(story.id, story);
    const roots = new Set<string>();
    for (const id of story.rootIds) {
      if (!objects.has(id) || objects.get(id)!.storyId !== story.id || objects.get(id)!.parentId !== null || roots.has(id)) fail('Word story root has no matching unique source object.');
      roots.add(id);
    }
  }
  for (const object of graph.objects) {
    if (!stories.has(object.storyId)) fail('Word object has no matching story.');
    for (const id of object.representationIds) {
      const representation = representations.get(id);
      if (!representation || (representation.ownerId ?? representation.sourceId) !== object.sourceId) fail('Word representation does not belong to its referenced source object.');
    }
  }
  const owned = new Set([...graph.stories.flatMap(story => story.rootIds), ...graph.objects.flatMap(object => object.childIds)]);
  const settled = new Set<string>();
  for (const object of graph.objects) {
    if (!owned.has(object.sourceId)) fail('Word source object has no source-order occurrence.');
    let item: WordObject | undefined = object;
    const path = new Set<string>();
    while (item && !settled.has(item.sourceId)) {
      if (path.has(item.sourceId) || path.size >= 128) fail('Word graph ancestry is cyclic or too deep.');
      path.add(item.sourceId);
      if (item.parentId !== null && !objects.has(item.parentId)) fail('Word source object has a missing parent.');
      item = item.parentId === null ? undefined : objects.get(item.parentId);
    }
    for (const id of path) settled.add(id);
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
  return { graph, options, objects, routes, stories, shortNotes: new Map(), representations, lossEvidence, issuesByOwner,
    knownLossSourceIds, structuralRevisionSourceIds, assets: new Map(options.resources ?? []), refs: new Map(),
    refRoutes: new Map(), markerOwners: new Map(), alerts: new Map(), alertSources: new Map(), requests: new Set(),
    resourceMarkers: new Map(), tableContracts: new Map(), width, maxLines, maxBytes };
}
function reps(object: WordObject, ctx: Context) { return object.representationIds.map(id => ctx.representations.get(id)!); }
function content(rep: WordRepresentation) {
  if (typeof rep.text === 'string') return rep.text;
  if (typeof rep.latex === 'string') return rep.latex;
  if (record(rep.content)) return typeof rep.content.text === 'string' ? rep.content.text : typeof rep.content.latex === 'string' ? rep.content.latex : undefined;
  return undefined;
}
export function isAdmittedWordRepresentation(rep: WordRepresentation) {
  return (rep.execution ?? rep.status) === 'ready' && rep.admission === 'accepted' && rep.correctness !== 'known-error';
}
function reading(object: WordObject, ctx: Context) {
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
  const plan = { backend: source.backend, bytes, sha256, ...(crop && { crop }), ...(fillRect && { fillRect }),
    ...(!crop && !fillRect && isImageMediaType(artifact.originalMediaType) && { originalMediaType: artifact.originalMediaType }) };
  if (typeof source.part === 'string') return { ...plan, part: source.part };
  return typeof source.field === 'string' ? { ...plan, field: source.field } : undefined;
}
function previewAsset(object: WordObject, ctx: Context): PublishedResource | undefined {
  const route = `${object.route}/preview.png`, existing = ctx.assets.get(route);
  if (existing?.type === 'image' && (existing.artifact || existing.wordPreview)) return existing;
  for (const rep of reps(object, ctx)) {
    const artifact = rep.artifact;
    if (!isAdmittedWordRepresentation(rep) || !artifact || !(rep.kind === 'static-image' || rep.role === 'preview')) continue;
    const width = artifact.width ?? object.attributes.width, height = artifact.height ?? object.attributes.height;
    if (!integer(width) || !integer(height)) continue;
    const stored = storedPreview(artifact), planned = stored ? undefined : plannedPreview(artifact);
    if (!stored && !planned) continue;
    const asset: PublishedResource = { type: 'image', selection: object.route, evidenceKind: 'embedded-asset', route,
      metadata: { width, height, renderer: 'word-saved-preview' }, ...(stored ?? { wordPreview: planned }) };
    ctx.assets.set(route, asset);
    return asset;
  }
  return undefined;
}
function ref(ctx: Context, route: string, label: string, kind = 'word-resource') {
  const uri = ctx.options.uri(route);
  ctx.refRoutes.set(uri,route);
  if (typeof uri !== 'string' || !uri) fail('URI callback returned an invalid address.');
  const referenceKind = ['text', 'grid', 'image', 'data', 'diagnostics'].includes(kind) ? kind
    : ['coverage', 'source'].includes(kind) ? 'data' : kind === 'issues' ? 'diagnostics' : 'text';
  ctx.refs.set(uri, { status: 'available', uri, reason: null, label: escapeWordText(label), kind: referenceKind });
  return uri;
}
interface AlertFacts {
  impact?: AlertImpact;
  count?: number;
  source?: string;
  sourceIds?: string[];
}
function alert(ctx: Context, code: string, message: string, severity = 'warning', facts: AlertFacts = {}) {
  const key = `${code}:${facts.source ?? ''}:${message}`;
  const { sourceIds, ...stored } = facts;
  const impact = stored.impact ?? codeImpact(code);
  ctx.alerts.set(key, { code, message: escapeWordText(message), severity, ...stored, ...(impact ? { impact } : {}) });
  if (sourceIds?.length) ctx.alertSources.set(key, sourceIds);
}
function markerRef(ctx: Context, owner: WordObject, route: string, label: string, kind: string) {
  const uri = ref(ctx, route, label, kind);
  const owners = ctx.markerOwners.get(uri) ?? new Set<string>();
  owners.add(owner.sourceId);
  ctx.markerOwners.set(uri, owners);
  return uri;
}

function unresolvedKind(object: WordObject, ctx: Context) {
  switch (object.kind) {
    case 'picture': case 'ole': case 'object': return 'image unavailable';
    case 'opaque': return (ctx.issuesByOwner.get(object.sourceId) ?? []).some(issue =>
      issue.code === 'DRAWING_CONTENT_UNSUPPORTED') ? 'drawing not rendered' : 'unresolved';
    case 'equation': return 'equation unreadable';
    case 'field': return object.attributes.resultStatus === 'missing' ? 'field result missing' : 'field incomplete';
    default: return 'unresolved';
  }
}

function marker(object: WordObject, ctx: Context, message: string, label?: string): Segment[] {
  const route = `${object.route}/recovery.txt`;
  const data = markerRef(ctx, object, `${object.route}/data.json`, `${object.kind} details`, 'data');
  const recovery = markerRef(ctx, object, route, `${object.kind} recovery`, 'text');
  ctx.requests.add(object.sourceId);
  const segment: Segment = {
    text: label ?? `[${unresolvedKind(object, ctx)} ${route}]`,
    ids: [object.sourceId],
    generated: true,
    resourceLink: { kind: 'unresolved', uri: recovery, data, title: escapeWordText(message) },
  };
  ctx.resourceMarkers.set(recovery, segment);
  return [segment];
}
function previewMarker(object: WordObject, ctx: Context, diagnostic?: string): Segment {
  const route = `${object.route}/preview.png`;
  const uri = markerRef(ctx, object, route, 'Saved source preview', 'image');
  const data = markerRef(ctx, object, `${object.route}/data.json`, 'Object details', 'data');
  const recovery = diagnostic
    ? markerRef(ctx, object, `${object.route}/recovery.txt`, 'Formula recovery', 'text') : undefined;
  if (diagnostic) ctx.requests.add(object.sourceId);
  const segment: Segment = {
    text: `[image ${route}${diagnostic ? '; formula conversion incomplete' : ''}]`,
    ids: [object.sourceId],
    generated: true,
    resourceLink: { kind: 'preview', uri, data, title: `${object.kind} ${object.sourceId}`,
      ...(diagnostic ? { diagnostic: escapeWordText(diagnostic), recovery } : {}) },
  };
  ctx.resourceMarkers.set(uri, segment);
  return segment;
}
function conversionReasons(object: WordObject, ctx: Context): string[] {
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
      reasons.push(`${String(diagnostic.code ?? 'CONVERSION_PARTIAL')}: ${String(diagnostic.message ?? 'Uninterpreted source')}${offset || streamOffset ? ` (${[offset,streamOffset].filter(Boolean).join('; ')})` : ''}${location ? `; source: ${location}` : ''}`);
    }
  }
  if (!reasons.length) for (const issue of ctx.issuesByOwner.get(object.sourceId) ?? []) if (/MATH|MTEF|OMML|AXMATH|EMBEDDED|EQ_FIELD/.test(issue.code)) reasons.push(`${issue.code}: ${issue.message}`);
  if (!reasons.length && reps(object, ctx).some(rep => rep.correctness === 'known-error')) {
    reasons.push('Known-error conversion retained as source evidence.');
  }
  return [...new Set(reasons)];
}
function excluded(object: WordObject) { return object.attributes.excludedFromDefault === true || object.attributes.disposition === 'excluded'; }
function paragraphSemantics(object: WordObject) {
  return wordParagraphSemantics(object.attributes);
}
function hasHeading(parts: readonly Segment[], object: WordObject): boolean {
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

export function wordRunDecorations(style: Record<string, unknown>): Decoration[] {
  const decorations: Decoration[] = [];
  if (typeof style.underline === 'string' && !['none', '0', 'false', 'off'].includes(style.underline)) {
    decorations.push({ kind: 'underline', style: escapeWordText(style.underline) });
  }
  if (typeof style.emphasisMark === 'string' && !['none', '0', 'false', 'off'].includes(style.emphasisMark)) {
    const language = record(style.languages) ? style.languages.eastAsia ?? style.languages.val : style.lang;
    decorations.push({ kind: 'emphasis', style: escapeWordText(style.emphasisMark), ...(typeof language === 'string' ? { language } : {}) });
  }
  if (style.dstrike === true) decorations.push({ kind: 'strike', style: 'double' });
  else if (style.strike === true) decorations.push({ kind: 'strike', style: 'single' });
  if (typeof style.highlight === 'string' && !['none', '0', 'false', 'off'].includes(style.highlight)) {
    decorations.push({ kind: 'highlight', style: escapeWordText(style.highlight) });
  }
  return decorations;
}
function fieldPieces(object: WordObject, ctx: Context): WordObject[] {
  return [object, ...(Array.isArray(object.attributes.continuationSourceIds)
    ? object.attributes.continuationSourceIds.map(id => ctx.objects.get(String(id))!) : [])];
}
function fieldContainsSource(field: WordObject, object: WordObject) {
  const span = field.attributes.sourceSpan;
  if (!record(span) || !record(span.start) || !record(span.end) || !Array.isArray(span.start.nodePath) || !Array.isArray(span.end.nodePath)) return true;
  if (object.storyId !== field.storyId) return true;
  const first = span.start.nodePath as number[], last = span.end.nodePath as number[], path = object.locator.nodePath;
  if (!Array.isArray(path) || object.locator.part !== span.start.part || object.locator.part !== span.end.part) return false;
  const compare = (a: number[], b: number[]) => { for (let i=0;i<Math.min(a.length,b.length);i++) if (a[i]!==b[i]) return a[i]!-b[i]!; return a.length-b.length; };
  return compare(first,path as number[]) <= 0 && compare(path as number[],last) <= 0;
}
function scopedFieldParts(object: WordObject, ctx: Context, stack: Set<string>): Segment[][] {
  const scope = ctx.fieldScope, range = ctx.fieldRange;
  ctx.fieldScope = undefined;
  ctx.fieldRange = object;
  try {
    return fieldPieces(object, ctx).map(piece => {
      const parts = segments(piece, ctx, stack);
      const paragraph = ctx.objects.get(String(piece.attributes.paragraphId ?? ''));
      return parts.map(part => ({...part, ids:[object.sourceId, ...(paragraph ? [paragraph.sourceId] : []), ...part.ids]}));
    }).filter(parts => parts.length > 0);
  } finally { ctx.fieldScope = scope; ctx.fieldRange = range; }
}

function shortStoryContent(parts: Segment[], limit: number): Segment[] | null {
  if (parts.some(part => part.tableBlock || part.resourceLink || part.text.includes('\n')
    || part.generated && !part.structural && part.text.trim())) return null;
  const rendered = scriptSegments(parts);
  const text = rendered.map(part => part.text).join('');
  return /\S|\u3000/u.test(text) && Array.from(text).length <= limit ? rendered : null;
}

function shortNoteContent(story: WordStory, ctx: Context): Segment[] | null {
  if (ctx.shortNotes.has(story.id)) return ctx.shortNotes.get(story.id)!;
  const root = story.rootIds.length === 1 ? ctx.objects.get(story.rootIds[0]!) : undefined;
  let content: Segment[] | null = null;
  if (root?.kind === 'paragraph' && story.attributes?.excludedFromDefault !== true && story.attributes?.excluded !== true) {
    const containsStoryReference = (object: WordObject): boolean => typeof object.attributes.storyRef === 'string'
      || object.childIds.some(id => containsStoryReference(ctx.objects.get(id)!));
    if (!containsStoryReference(root)) content = shortStoryContent(segments(root, ctx), 200);
  }
  ctx.shortNotes.set(story.id, content);
  return content;
}

function inlineStoryMarker(label: string, parts: Segment[], owner: WordObject): Segment[] {
  const start = `[${label}: `;
  const body = parts.map(part => ({ ...part, text: part.text.replace(/[\]|]/gu, '\\$&') }));
  const inlineMarker = { text: `${start}${body.map(part => part.text).join('')}]` };
  return [
    { text: start, ids: [owner.sourceId], generated: true, inlineMarker },
    ...body.map(part => ({ ...part, ids: [owner.sourceId, ...part.ids], inlineMarker })),
    { text: ']', ids: [owner.sourceId], generated: true, inlineMarker },
  ];
}

function textboxSegments(owner: WordObject, story: WordStory, ctx: Context, stack: Set<string>): Segment[] {
  const blocks = story.rootIds.map(id => {
    const root = ctx.objects.get(id)!;
    const parts = root.kind === 'table' && (!excluded(root) || ctx.options.review)
      ? [tableSegment(root, stack)] : segments(root, ctx, stack);
    return { root, parts };
  });
  const visible = blocks.filter(({ parts }) => parts.some(part =>
    part.tableBlock || part.decorations?.length || /\S|\u3000/u.test(part.text)));
  if (!visible.length) return [];
  const newline: Segment = { text: '\n', ids: [owner.sourceId], generated: true };
  const first = visible[0]!;
  const short = !ctx.portable && blocks.length === 1 && first.root.kind === 'paragraph'
    ? shortStoryContent(first.parts, 80) : null;
  const link: ResourceLink | undefined = ctx.portable ? {
    kind: 'story', uri: ref(ctx, `${story.route}/reading.txt`, 'Textbox source story', 'story'),
    title: 'Textbox source story',
  } : undefined;
  const opening: Segment[] = short ? inlineStoryMarker('textbox', short, owner) : [
    { text: link ? `[textbox: ${story.route}]` : '[textbox]', ids: [owner.sourceId], generated: true,
      ...(link ? { resourceLink: link } : {}) },
  ];
  if (link) ctx.resourceMarkers.set(link.uri, opening[0]!);
  const result = [newline, ...opening, newline];
  if (!short) {
    for (const { parts } of visible) {
      result.push(...parts.map(part => ({ ...part, ids: [owner.sourceId, ...part.ids] })), newline);
    }
    if (!ctx.portable) result.push({ text: '[/textbox]', ids: [owner.sourceId], generated: true }, newline);
  }
  const layout = owner.attributes.layout;
  if (record(layout) && layout.kind === 'floating' && typeof layout.anchorParagraphId === 'string') {
    alert(ctx, 'READING_ORDER_ANCHORED',
      'Floating textbox content follows its source anchor paragraph; absolute placement remains unverified.', 'info');
    const anchorParagraphId = layout.anchorParagraphId;
    return result.map(part => ({ ...part, anchoredTo: anchorParagraphId }));
  }
  return result;
}

function noteSegments(owner: WordObject, story: WordStory, ctx: Context): Segment[] {
  const kind = ['footnote', 'endnote', 'comment'].includes(story.kind) ? story.kind : 'note';
  const noteId = story.attributes?.noteId ?? owner.attributes.noteId ?? story.route.split('/').at(-1);
  const number = typeof noteId === 'string' || typeof noteId === 'number' ? String(noteId) : '';
  const label = /^-?\d+$/u.test(number) ? `${kind} ${number}` : kind;
  const short = ctx.portable ? null : shortNoteContent(story, ctx);
  const route = `${story.route}/reading.txt`;
  const uri = markerRef(ctx, owner, route, `${kind} story`, 'story');
  if (short) return inlineStoryMarker(label, short, owner);
  const segment: Segment = {
    text: `[${label} ${route}]`, ids: [owner.sourceId], generated: true,
    resourceLink: { kind: 'story', uri, title: `${kind} source story` },
  };
  ctx.resourceMarkers.set(uri, segment);
  return [segment];
}

function segments(object: WordObject, ctx: Context, stack = new Set<string>()): Segment[] {
  if (stack.has(object.sourceId) || stack.size >= 128) fail('Word source traversal is cyclic or too deep.');
  const next = new Set(stack).add(object.sourceId), attr = object.attributes;
  if (ctx.fieldRange && object !== ctx.fieldRange && (!object.childIds.length || nontext.has(object.kind) || reading(object,ctx)) && !fieldContainsSource(ctx.fieldRange,object)) return [];
  if (object.sourceId === ctx.fieldScope) {
    const result: Segment[] = [];
    for (const parts of scopedFieldParts(object, ctx, stack)) {
      if (result.length) result.push({text:'\n', ids:[object.sourceId, parts[0]!.ids.at(-1)!], generated:true});
      result.push(...parts);
    }
    return result;
  }
  if (excluded(object) && !ctx.options.review) {
    const field = object.kind === 'field' ? object : object.kind === 'field-fragment' && typeof attr.fieldId === 'string' ? ctx.objects.get(attr.fieldId) : undefined;
    if (field && record(field.attributes.sourceSpan)) return object.childIds.flatMap(id => segments(ctx.objects.get(id)!,ctx,next))
      .filter(part => !fieldContainsSource(field,ctx.objects.get(part.ids.at(-1)!)!));
    if (attr.hidden === true || record(attr.style) && attr.style.hidden === true) {
      const route = `${object.route}/data.json`;
      const uri = markerRef(ctx, object, route, 'Hidden source content', 'data');
      const text = ctx.portable ? `[Hidden content: ${escapeWordText(uri)}]` : `[hidden ${route}]`;
      return [{ text, ids: [object.sourceId], generated: true, evidenceUris: [uri] }];
    }
    return [];
  }
  const admitted = reading(object, ctx);
  if (ctx.options.review && excluded(object) && object.kind === 'text' && typeof attr.text === 'string') {
    return [{ text: `[Excluded source${attr.fieldInstruction ? ' field instruction; not executed' : ''}: ${escapeWordText(attr.text)}]`, ids: [object.sourceId], generated: true }];
  }
  if (typeof attr.storyRef === 'string') {
    const story = ctx.stories.get(attr.storyRef);
    if (story) return story.kind === 'textbox' ? textboxSegments(object, story, ctx, next) : noteSegments(object, story, ctx);
    return marker(object, ctx, 'referenced source story is unavailable');
  }
  if (object.kind === 'note') return marker(object, ctx, 'referenced note story is unavailable');
  if (admitted) {
    let text = escapeWordText(content(admitted)!);
    const style = record(attr.style) ? attr.style : {};
    const script = wordRunScript(style), decorations = wordRunDecorations(style);
    const math = admitted.kind === 'latex' || typeof admitted.latex === 'string';
    const mathDelimiter = math && !script ? attr.display === true ? '$$' : '$' : undefined;
    if (mathDelimiter) text = `${mathDelimiter}${text}${mathDelimiter}`;
    if (ctx.options.review && excluded(object)) text = `[Excluded source: ${text}]`;
    const result: Segment[] = [{ text, ids: [object.sourceId], ...(decorations.length ? {decorations} : {}), ...(attr.generatedDiagnostic === true ? {generated:true} : {}), ...(math ? {math:true} : {}), ...(mathDelimiter ? {mathDelimiter} : {}), ...(script ? { script } : {}) }];
    if (math && admitted.sourceCoverage === 'partial') {
      const diagnostic = `partial mathematical conversion; ${conversionReasons(object,ctx).join(' | ') || 'inspect source diagnostics'}`;
      const asset=previewAsset(object,ctx);
      result.push(...(asset?.type==='image' ? [previewMarker(object, ctx, diagnostic)] : marker(object,ctx,diagnostic)));
    }
    if(!math && admitted.sourceCoverage==='partial' && attr.binaryTextOnly===true && attr.generatedDiagnostic!==true){
      const reasons=(ctx.issuesByOwner.get(object.sourceId) ?? []).map(issue=>`${issue.code}: ${issue.message}`);
      result.push(...marker(object,ctx,`partial binary source extraction; ${reasons.join(' | ') || 'original stream ranges are retained; text or object interpretation is incomplete'}`));
    }
    if (!math && admitted.sourceCoverage === 'partial' && object.kind === 'field') {
      result.push(...marker(object, ctx, 'partial field instruction; mathematical meaning is unresolved; inspect the complete source evidence'));
    }
    return result;
  }
  if (object.kind === 'tab') return [{ text: '\t', ids: [object.sourceId] }];
  if (['break', 'line-break'].includes(object.kind)) return [{ text: '\n', ids: [object.sourceId] }];
  if (object.kind === 'no-break-hyphen') return [{ text: '‑', ids: [object.sourceId] }];
  if (object.kind === 'soft-hyphen') return [{ text: '\\u00ad', ids: [object.sourceId] }];
  if (object.kind === 'picture' || object.kind === 'ole' || object.kind === 'object') {
    const asset = previewAsset(object, ctx);
    const reasons=conversionReasons(object,ctx);
    if (asset) return [previewMarker(object, ctx, reasons.length ? reasons.join(' | ') : undefined)];
    if (reasons.length) return marker(object,ctx,reasons.join(' | '));
  }
  if (object.kind === 'equation' || object.kind === 'symbol') {
    const known = reps(object, ctx).some(rep => rep.correctness === 'known-error');
    return marker(object, ctx, known ? 'known-error conversion withheld from reading' : 'no admitted text representation');
  }
  if (object.kind === 'field' && attr.resultStatus === 'missing') return marker(object, ctx, `${typeof attr.fieldClass === 'string' ? attr.fieldClass + ' field; ' : ''}saved field result unavailable; instruction not executed`);
  if (leaves.has(object.kind)) return marker(object, ctx, 'source text has no admitted representation');
  if (nontext.has(object.kind) || attr.disposition === 'unresolved' && !object.childIds.length) return marker(object, ctx, 'source content is unresolved or unsupported');
  if (!object.childIds.length && !['paragraph', 'table', 'row', 'cell', 'body', 'story'].includes(object.kind) && !containers.has(object.kind)) return marker(object, ctx, 'source kind is unsupported');
  const result: Segment[] = [];
  if(object.kind==='paragraph' && ctx.structuralRevisionSourceIds.has(object.sourceId)){
    const route = `${object.route}/data.json`;
    const details = markerRef(ctx, object, route, 'Structural revision source', 'data');
    const review = ref(ctx, 'review/reading.txt', 'Review source revisions', 'text');
    const text = ctx.portable ? `[结构修订未完整解释; Details: ${details}; Review: ${review}] `
      : `[revision ${route}; 结构修订未完整解释] `;
    result.push({ text, ids: [object.sourceId], generated: true, evidenceUris: [details, review] });
  }
  for (const id of object.childIds) {
    const child = ctx.objects.get(id)!;
    if (child.kind === 'table') {
      result.push(tableSegment(child, next));
    } else {
      const children = segments(child, ctx, next);
      if (child.kind === 'paragraph' && result.length && children.length) result.push({ text: '\n', ids: [object.sourceId], generated: true });
      const field = object.kind === 'field' ? object : object.kind === 'field-fragment' && typeof attr.fieldId === 'string' ? ctx.objects.get(attr.fieldId) : undefined;
      for (const segment of children) {
        const source = ctx.objects.get(segment.ids.at(-1)!)!;
        const inside = !field || fieldContainsSource(field,source);
        const owners = inside ? [object.sourceId, ...(field && field !== object ? [field.sourceId] : [])] : [];
        result.push({ ...segment, ids: [...owners, ...segment.ids] });
      }
    }
  }
  if (object.kind === 'paragraph') {
    const anchored = result.filter(part => part.anchoredTo === object.sourceId);
    if (anchored.length) {
      const body = result.filter(part => part.anchoredTo !== object.sourceId);
      result.splice(0, result.length, ...body, ...anchored.map(({anchoredTo, ...part}) => part));
    }
  }
  if (object.kind === 'paragraph') {
    const { heading, numbering, level } = paragraphSemantics(object);
    const originalLength = result.length;
    if (heading) {
      let retained = 0;
      for (const part of result) {
        const source = part.resourceLink?.kind === 'unresolved' ? ctx.objects.get(part.ids.at(-1)!) : undefined;
        if (source?.storyId === object.storyId && source.attributes.drawingDecoration) continue;
        result[retained++] = part;
      }
      result.length = retained;
    }
    const hasText = result.some(part => part.text.trim());
    const hasNumbering = numbering?.status === 'unresolved' || typeof attr.resolvedMarker === 'string' && attr.resolvedMarker.length > 0;
    const prefix: Segment[] = [];
    if (heading && (hasText || result.length === originalLength && hasNumbering)) {
      prefix.push({ text: `${'#'.repeat(heading)} `, ids: [object.sourceId], generated: true, structural: 'heading' });
    }
    if (numbering?.status === 'unresolved') {
      if (level) prefix.push({ text: '  '.repeat(level), ids: [object.sourceId], generated: true, structural: 'list' });
      if (ctx.portable) {
        prefix.push(...marker(object, ctx, 'Automatic numbering requires source numbering evidence.',
          '[list number unresolved]'));
      } else {
        prefix.push({ text: '[list number unresolved]', ids: [object.sourceId], generated: true });
      }
      prefix.push({ text: ' ', ids: [object.sourceId], generated: true });
    }
    else if (typeof attr.resolvedMarker === 'string' && attr.resolvedMarker) prefix.push({ text: `${'  '.repeat(level)}${escapeWordText(attr.resolvedMarker)} `, ids: [object.sourceId], generated: true, structural: 'list' });
    else if (hasText && numbering && numbering.status !== 'resolved') prefix.push({ text: `${'  '.repeat(level)}- `, ids: [object.sourceId], generated: true, structural: 'list' });
    result.unshift(...prefix);
  }
  if (ctx.options.review && attr.revision) {
    const revision = record(attr.revision) ? attr.revision.kind ?? 'unknown' : attr.revision;
    result.unshift({ text: `[Revision ${escapeWordText(String(revision))}] `, ids: [object.sourceId], generated: true });
  }
  if (object.kind === 'ruby') {
    alert(ctx, 'WORD_RUBY_UNSUPPORTED', `${object.route}: ruby relationship is retained in data; reading contains source children.`, 'warning', { sourceIds: [object.sourceId] });
    result.unshift({ text: '[Ruby structure — see source data] ', ids: [object.sourceId], generated: true });
  }
  return result;
}
function tableSegment(object: WordObject, stack: Set<string>): Segment {
  return {text:'',ids:[object.sourceId],tableBlock:{sourceId:object.sourceId,ancestors:[...stack]}};
}
function newFlow(mapOnly?: true): Flow { return { lines: [], lineCount: 0, spans: [], blocks: [], generated: [], bytes: 0, mapOnly }; }
function decorationBoundary(decoration: Decoration, closing: boolean, ids: string[], preserveWhitespace: boolean): Segment {
  const tag = decoration.kind === 'underline' ? 'u' : decoration.kind === 'strike' ? 's'
    : decoration.kind === 'highlight' ? 'mark' : 'span';
  const attribute = decoration.kind === 'highlight' ? ` data-highlight="${html(decoration.style)}"`
    : decoration.kind === 'emphasis' ? ` data-emphasis="${html(decoration.style)}"`
    : decoration.style === 'single' ? '' : ` data-style="${html(decoration.style)}"`;
  return {text:closing ? `</${tag}>` : `<${tag}${attribute}>`, ids, generated:true, decorationTag:{...decoration,closing,preserveWhitespace}};
}
function decorateSegments(input: Segment[]): Segment[] {
  const decorated: Segment[] = [];
  for (let index = 0; index < input.length;) {
    const first = input[index++]!;
    if (!first.decorations?.length) { decorated.push(first); continue; }
    const group = [first];
    while (index < input.length) {
      const next = input[index]!;
      if (JSON.stringify(next.decorations) !== JSON.stringify(first.decorations)) break;
      group.push(next); index++;
    }
    const ids = [...new Set(group.flatMap(segment => segment.ids))];
    const preserveWhitespace = group.some(segment => /\s/.test(segment.text));
    decorated.push(...[...first.decorations].reverse().map(label => decorationBoundary(label, false, ids, preserveWhitespace)));
    decorated.push(...group.map(({decorations, ...segment}) => segment));
    decorated.push(...first.decorations.map(label => decorationBoundary(label, true, ids, preserveWhitespace)));
  }
  return decorated;
}
function scriptSegments(input: Segment[]): Segment[] {
  const result: Segment[] = [];
  for (let index = 0; index < input.length;) {
    const part = input[index]!;
    if (!part.script) { result.push(part); index++; continue; }
    const group: Segment[] = [];
    while (index < input.length && input[index]!.script === part.script) group.push(input[index++]!);
    const uniform = group.every(segment => JSON.stringify(segment.decorations) === JSON.stringify(part.decorations));
    const parts = group.map(({script, decorations, ...segment}) => ({...segment, ...(!uniform && decorations ? {decorations} : {})}));
    const content = uniform ? parts : decorateSegments(parts);
    if (!uniform || !part.decorations?.length) {
      for (let i = 0; i < content.length; i++) { content[i]!.text = content[i]!.text.trimStart(); if (content[i]!.text) break; }
      for (let i = content.length - 1; i >= 0; i--) { content[i]!.text = content[i]!.text.trimEnd(); if (content[i]!.text) break; }
    }
    const raw = content.map(segment => segment.text).join('');
    const value = uniform && part.decorations?.length ? raw : raw.trim();
    if (!value && !part.decorations?.length) continue;
    const ids = [...new Set(group.flatMap(segment => segment.ids))];
    result.push({ text: `${part.script === 'super' ? '^' : '_'}{${value}}`, ids, generated: true, scriptGroup: part.script,
      ...(uniform && part.decorations ? {decorations: part.decorations} : {}), scriptParts: content });
  }
  const decorated = decorateSegments(result), separated: Segment[] = [];
  let previous: Segment | undefined;
  for (const part of decorated) {
    if (part.tableBlock) { separated.push(part); previous=undefined; continue; }
    if (previous?.mathDelimiter && part.mathDelimiter) separated.push({text:' ', ids:[], generated:true});
    separated.push(part);
    if (part.text) previous = part;
  }
  return separated;
}
function appendLine(flow: Flow, text: string, ctx: Context) {
  if (!flow.mapOnly) {
    flow.bytes += Buffer.byteLength(text) + 1;
    if (flow.lineCount >= ctx.maxLines || flow.bytes > ctx.maxBytes) fail('Word reading exceeds its byte or line budget.', true);
    flow.lines.push(text);
  }
  flow.lineCount++;
}
function resourceLinkUris(link: ResourceLink): string[] {
  if (link.kind === 'story') return [link.uri];
  return [link.uri, link.data, ...(link.recovery ? [link.recovery] : [])];
}

const RESERVED_START = new RegExp(
  '^\\s*\\[(?:page|slide|sheet|workbook|formula|table|image|figure|media|textbox|labels|drawing|comment|footnote|endnote'
  + '|note|small|code|continued|equation|field|list|unresolved|hidden|revision)\\b', 'iu',
);

export function singlePlainWordLine(text: string, width: number): string | undefined {
  if (/[\r\n]/.test(text)) return undefined;
  const line = escapeWordText(text);
  const escaped = RESERVED_START.test(line) ? `\\${line}` : line;
  if (line.length * 2 > width) return undefined;
  return /\S|\u3000/u.test(line) ? escaped : '';
}

function appendSegments(flow: Flow, input: Segment[], ctx: Context) {
  if (!input.length) return;
  let line = '', width = 0, scalar = 0;
  let inlineMarker: Segment['inlineMarker'];
  let decorationDepth = 0, decoratedBlank = false;
  const pending: { ids: string[]; start: number; end: number; generated?: boolean }[] = [];
  const flush = () => {
    if (decoratedBlank || /\S|\u3000/u.test(line)) {
      const number = flow.lineCount + 1;
      const first = pending.find(piece => piece.end > line.length - line.trimStart().length);
      const escaped = first && !first.generated && RESERVED_START.test(line) ? 1 : 0;
      appendLine(flow, escaped ? `\\${line}` : line, ctx);
      if (escaped) flow.generated.push({ startLine: number, endLine: number, reason: 'reserved marker escape' });
      for (const piece of pending) {
        for (const id of new Set(piece.ids)) {
          const object = ctx.objects.get(id)!;
          flow.spans.push({ sourceId: id, route: object.route, locator: object.locator, startLine: number,
            endLine: number, startChar: piece.start + escaped, endChar: piece.end + escaped,
            precision: 'unicode-scalar', ...(piece.generated ? { generated: true } : {}) });
        }
        if (piece.generated) {
          flow.generated.push({ startLine: number, endLine: number, reason: 'object marker or structural annotation' });
        }
      }
    }
    line = ''; width = 0; scalar = 0; pending.length = 0; decoratedBlank = false;
  };
  for (const segment of scriptSegments(input)) {
    if (segment.tableBlock) {
      if (line || pending.length) flush();
      const startLine = flow.lineCount + 1;
      emitObject(ctx.objects.get(segment.tableBlock.sourceId)!, ctx, flow, new Set(segment.tableBlock.ancestors));
      if (flow.lineCount >= startLine) for (const id of new Set(segment.ids)) {
        const source=ctx.objects.get(id)!;
        flow.spans.push({sourceId:id,route:source.route,locator:source.locator,startLine,endLine:flow.lineCount,precision:'block'});
      }
      continue;
    }
    if (segment.inlineMarker && segment.inlineMarker !== inlineMarker && line
      && (width + displayWidth(segment.inlineMarker.text) > ctx.width
        || line.length + segment.inlineMarker.text.length > ctx.width)) flush();
    inlineMarker = segment.inlineMarker;
    const tokens = (segment.generated || inlineMarker
      ? segment.text.split(/(\n)/) : segment.text.split(/(\n|[^\S\n]+|docio:\/\/[^\s]+|[\p{L}\p{N}_./:+%=-]+)/u))
      .filter(Boolean);
    for (const token of tokens) {
      if (token === '\n') { flush(); continue; }
      if (!inlineMarker && line && (width + displayWidth(token) > ctx.width || line.length + token.length > ctx.width)) {
        flush();
      }
      if (flow.referenceLines) {
        const uris = segment.resourceLink ? resourceLinkUris(segment.resourceLink)
          : segment.evidenceUris?.filter(uri => token.includes(escapeWordText(uri)));
        if (uris?.length) {
          const number = flow.lineCount + 1;
          const recorded = flow.referenceLines.get(number);
          if (recorded) recorded.push(...uris);
          else flow.referenceLines.set(number, uris);
        }
      }
      const atomic = inlineMarker || segment.generated || /^docio:\/\//.test(token)
        || token.length <= Math.max(ctx.width, 2000);
      for (const grapheme of atomic ? [token] : [...segmentation.segment(token)].map(item => item.segment)) {
      if (grapheme === '\n') { flush(); continue; }
      const size = displayWidth(grapheme);
      if (!atomic && (size > ctx.width || grapheme.length > ctx.width)) fail('A Word grapheme exceeds the line width or UTF-16 budget.', true);
      if (!atomic && (width + size > ctx.width || line.length+grapheme.length>ctx.width)) flush();
      const start = scalar;
      line += grapheme; width += size; scalar += Array.from(grapheme).length;
      if (decorationDepth > 0 && !segment.generated && !/\S/u.test(grapheme)) decoratedBlank = true;
      const previous = pending.at(-1);
      if (previous && previous.generated === segment.generated && previous.end === start && previous.ids.join('\0') === segment.ids.join('\0')) previous.end = scalar;
      else pending.push({ ids: segment.ids, start, end: scalar, generated: segment.generated });
      }
    }
    if (segment.decorationTag) decorationDepth += segment.decorationTag.closing ? -1 : 1;
  }
  if (line || pending.length || !input.some(segment=>segment.tableBlock)) flush();
}
function tableCells(object: WordObject, ctx: Context) {
  const result: WordObject[] = [];
  const walk = (item: WordObject, depth: number) => {
    if (depth > 128) fail('Word table nesting exceeds budget.');
    for (const id of item.childIds) {
      const child = ctx.objects.get(id)!;
      if (child.kind === 'cell') result.push(child);
      else if (child.kind !== 'table') walk(child, depth + 1);
    }
  }; walk(object, 0); return result;
}
function wordTableEvidence(object: WordObject, ctx: Context): TableIR {
  const offset = object.attributes.coordinateBase === 0 ? 1 : 0;
  const cells = tableCells(object, ctx).map(cell => {
    const ids = visibleSourceIds([cell.sourceId], ctx);
    const pictures = [...ids].map(id => ctx.objects.get(id)!).filter(item => visualOnly(item, ctx));
    const rawText = segments(cell, ctx, new Set()).filter(part => !part.generated || part.text === '\n').map(part => part.text).join('');
    return { text: rawText, rawText, sourceObject: cell.sourceId,
      start_row_offset_idx: Number(cell.attributes.row) + offset - 1,
      start_col_offset_idx: Number(cell.attributes.column ?? cell.attributes.col) + offset - 1,
      row_span: Number(cell.attributes.rowSpan ?? 1), col_span: Number(cell.attributes.columnSpan ?? cell.attributes.colSpan ?? 1),
      visualOnly: pictures.length > 0 && !rawText.trim(),
      imageSources: pictures.map(item => ({ sourceObject: item.sourceId, route: item.route })),
      latexEscaping: 'raw',
      ...( [...ids].find(id => ctx.objects.get(id)!.kind === 'equation') ? { formulaSource: [...ids].find(id => ctx.objects.get(id)!.kind === 'equation'), associationConfidence: 'source-cell-containment' } : {}),
    };
  });
  return { self_ref: object.route, sourceObject: object.sourceId,
    visualOnly: cells.some(cell => cell.visualOnly) && cells.every(cell => !cell.rawText.trim()),
    imageCells: cells.filter(cell => cell.imageSources.length).map(cell => ({row: cell.start_row_offset_idx, column: cell.start_col_offset_idx, sourceObject: cell.sourceObject, imageSources: cell.imageSources})),
    data: { table_cells: cells }, ...(ctx.tableContracts.has(object.sourceId) ? {projection: ctx.tableContracts.get(object.sourceId)} : {}) };
}

function emitRecordTable(object: WordObject, cells: WordObject[], ctx: Context, flow: Flow, stack: Set<string>) {
  const unsupported = (item: WordObject): boolean => item.childIds.some(id => {
    const child = ctx.objects.get(id)!;
    return child.kind === 'row' ? unsupported(child) : child.kind !== 'cell';
  });
  if (!cells.length || unsupported(object)) return false;
  const offset = object.attributes.coordinateBase === 0 ? 1 : 0;
  type SourceCell = TableRecordCell & { object: WordObject; area: Rectangle; parts: Segment[] };
  const anchors = new Map<string, SourceCell>();
  const continuations: SourceCell[] = [];
  const merges: Rectangle[] = [];
  let rows = 0, columns = 0;
  for (const cell of cells) {
    const attr = cell.attributes;
    const row = Number(attr.row) + offset, col = Number(attr.column ?? attr.col) + offset;
    const rowSpan = Number(attr.rowSpan ?? 1), colSpan = Number(attr.columnSpan ?? attr.colSpan ?? 1);
    if (![row, col, rowSpan, colSpan].every(integer) || col + colSpan - 1 > 256) return false;
    const parts = scriptSegments(segments(cell, ctx, stack));
    if (parts.some(part => part.tableBlock)) return false;
    const text = parts.map(part => part.text).join('');
    const area = { firstRow: row, lastRow: row + rowSpan - 1, firstCol: col, lastCol: col + colSpan - 1 };
    const source: SourceCell = { row, col, text, object: cell, area, parts,
      pipeText: parts.map(part => pipeReadingCell(part.text, !!(part.math || part.scriptGroup || part.decorationTag))).join('') };
    if (['continue', 'continuation', 'vMerge-continue'].includes(String(attr.merge))) {
      continuations.push(source);
      continue;
    }
    const key = `${row}:${col}`;
    if (anchors.has(key)) return false;
    anchors.set(key, source);
    if (rowSpan > 1 || colSpan > 1) merges.push(area);
    rows = Math.max(rows, area.lastRow);
    columns = Math.max(columns, area.lastCol);
  }
  for (const continuation of continuations) {
    const { row, col } = continuation;
    const anchor = [...anchors.values()].find(({ area }) =>
      area.firstRow < row && area.lastRow >= row && area.firstCol <= col && area.lastCol >= col);
    if (!anchor) return false;
    if (continuation.text.trim()) {
      if (anchor.text) anchor.parts.push({ text: '\n', ids: [] });
      anchor.text += (anchor.text ? '\n' : '') + continuation.text;
    }
    for (const part of continuation.parts) anchor.parts.push(part);
  }
  if (!rows || !columns || rows * columns > (ctx.options.grid?.maxRangeCells ?? 2_000_000)) return false;
  for (const source of anchors.values()) source.atomic = atomicSegments(source.parts);
  const cellPath = (row: number, col: number) => {
    const source = anchors.get(`${row}:${col}`);
    return source ? `${source.object.route}/reading.txt` : `${object.route}/data.json`;
  };
  let rendered;
  try {
    const width = ctx.options.maxTableRowBytes === Number.MAX_SAFE_INTEGER ? Number.MAX_SAFE_INTEGER : ctx.width;
    rendered = renderTableRecords({ rows, columns, cells: anchors, merges, forceRecords: false,
      maxLineChars: width, maxCellCharacters: ctx.options.grid?.maxCellCharacters ?? 1024,
      maxViewBytes: ctx.maxBytes, maxMergeChecks: ctx.options.grid?.maxMergeChecks ?? 2_000_000, cellPath });
  } catch (error) {
    if (error instanceof DocumentError && error.code === 'DOCUMENT_WORKER_PROTOCOL') return false;
    throw error;
  }
  const startLine = flow.lineCount + 1;
  appendLine(flow, `[table ${rows}x${columns}]`, ctx);
  flow.generated.push({ startLine, endLine: startLine, reason: 'table dimensions' });
  let previousTextRow = 0;
  for (const { line, row, columns: sourceColumns } of rendered.attribution) {
    const text = rendered.lines[line - 1]!;
    appendLine(flow, text, ctx);
    const number = flow.lineCount;
    for (const col of sourceColumns) {
      const source = anchors.get(`${row}:${col}`);
      if (!source) continue;
      const ids = new Set([source.object.sourceId]);
      for (const part of source.parts) for (const id of part.ids) ids.add(id);
      const path = cellPath(row, col);
      if (text.includes(` chars ${path}]`)) {
        const uri = ref(ctx, path, 'Full rich cell', 'cell');
        if (flow.referenceLines) {
          const references = flow.referenceLines.get(number) ?? [];
          references.push(uri);
          flow.referenceLines.set(number, references);
        }
        alert(ctx, 'WORD_CELL_PREVIEW', `${source.object.route}: cell is a bounded preview; full rich cell is available.`,
          'warning', { sourceIds: [source.object.sourceId] });
      } else if (rendered.format === 'text' && previousTextRow !== row) {
        addWordTableCharacterSpans(source.parts, flow, ctx, number, 0, part => tableVisibleText(part.text));
        previousTextRow = row;
      } else if (rendered.format === 'pipe') {
        let columnStart = 2;
        for (let column = 1; column < col; column++) {
          columnStart += Array.from(anchors.get(`${row}:${column}`)?.pipeText ?? '').length + 3;
        }
        addWordTableCharacterSpans(source.parts, flow, ctx, number, columnStart,
          part => pipeReadingCell(part.text, !!(part.math || part.scriptGroup || part.decorationTag)));
      }
      if (flow.referenceLines) for (const part of source.parts) {
        if (!part.resourceLink || !part.text || !text.includes(quoteCell(part.text).slice(1, -1))) continue;
        const references = flow.referenceLines.get(number) ?? [];
        references.push(...resourceLinkUris(part.resourceLink));
        flow.referenceLines.set(number, references);
      }
      for (const id of ids) {
        const owner = ctx.objects.get(id)!;
        flow.spans.push({ sourceId: id, route: owner.route, locator: owner.locator,
          startLine: number, endLine: number, precision: 'block' });
      }
    }
  }
  flow.spans.push({ sourceId: object.sourceId, route: object.route, locator: object.locator,
    startLine, endLine: flow.lineCount, precision: 'block' });
  flow.generated.push({ startLine, endLine: flow.lineCount, reason: rendered.format === 'pipe'
    ? 'pipe delimiters; first source row is display header; semantic header role unverified'
    : 'table records retain source cell coordinates' });
  if (!flow.mapOnly) flow.blocks.push({ blockId: object.sourceId, startLine, endLine: flow.lineCount, label: object.route,
    mapping: `source-table-${rendered.format === 'pipe' ? 'markdown' : rendered.format}`,
    locations: [{ table: object.route, coordinateSpace: 'word-source-grid' }] });
  ctx.tableContracts.set(object.sourceId, rendered.format === 'pipe' ? TABLE_MARKDOWN_CONTRACT
    : rendered.format === 'records' ? TABLE_GRID_CONTRACT : { format: 'text', sourceHeader: false });
  return true;
}

function addWordTableCharacterSpans(
  parts: readonly Segment[],
  flow: Flow,
  ctx: Context,
  firstLine: number,
  firstChar: number,
  format: (part: Segment) => string,
) {
  let line = firstLine, offset = firstChar;
  for (const part of parts) {
    for (const [index, group] of format(part).split('\n').entries()) {
      if (index) { line++; offset = 0; }
      const length = Array.from(group).length;
      if (!length) continue;
      for (const id of new Set(part.ids)) {
        const source = ctx.objects.get(id)!;
        flow.spans.push({ sourceId: id, route: source.route, locator: source.locator, startLine: line, endLine: line,
          startChar: offset, endChar: offset + length, precision: 'unicode-scalar',
          ...(part.generated ? { generated: true } : {}) });
      }
      offset += length;
    }
  }
}

function atomicSegments(parts: readonly Segment[]): AtomicTextRange[] {
  const atomic: AtomicTextRange[] = [];
  let start = 0;
  for (const part of parts) {
    const end = start + part.text.length;
    if (part.resourceLink && end > start) atomic.push({ start, end });
    start = end;
  }
  return atomic;
}

function emitTable(object: WordObject, ctx: Context, flow: Flow, stack: Set<string>) {
  if (stack.has(object.sourceId) || stack.size >= 128) fail('Word table traversal is cyclic or too deep.');
  const cells = tableCells(object, ctx), startLine = flow.lineCount + 1;
  const evidence = wordTableEvidence(object, ctx);
  for (const warning of tableVisualWarnings(evidence)) {
    const imageCells = evidence.imageCells?.length;
    alert(ctx, warning.split(':')[0]!, `${object.route}: ${warning}`, 'warning', { sourceIds: [object.sourceId], ...(imageCells ? { count: imageCells } : {}) });
  }
  if (evidence.visualOnly) appendSegments(flow, [{text: `[Table ${object.route.split('/').at(-1)}; visual-only; ${evidence.imageCells?.length ?? 0} image cells]`, ids: [object.sourceId], generated: true}], ctx);
  const next = new Set(stack).add(object.sourceId);
  if (emitRecordTable(object, cells, ctx, flow, next)) return;
  ctx.tableContracts.set(object.sourceId, {format: 'source-cell-records', syntheticHeader: false, sourceHeader: false, coordinates: 'table-local-record-labels', latexEscaping: 'literal'});
  const label = (cell: WordObject) => {
    const attr = cell.attributes, offset = object.attributes.coordinateBase === 0 ? 1 : 0;
    const row = Number(attr.row) + offset, column = Number(attr.column ?? attr.col) + offset;
    const rowSpan = Number(attr.rowSpan ?? 1), columnSpan = Number(attr.columnSpan ?? attr.colSpan ?? 1);
    if (![row, column, rowSpan, columnSpan].every(integer)) return undefined;
    return { row, column, rowSpan, columnSpan };
  };
  const cellParts = new Map(cells.map(cell => [cell.sourceId, scriptSegments(segments(cell, ctx, next))]));
  appendSegments(flow, [{ text: `[Table: ${object.route}; source rows; cells retain source coordinates]`,
    ids: [object.sourceId], generated: true }], ctx);
  let previousRow: unknown;
  const walk = (item: WordObject) => {
    for (const id of item.childIds) {
      const child = ctx.objects.get(id)!;
      if (child.kind === 'row') { walk(child); continue; }
      if (child.kind !== 'cell') {
        appendSegments(flow, marker(object, ctx, 'table grid structure is unsupported; ordered source cells follow'), ctx);
        emitObject(child, ctx, flow, next); continue;
      }
      const position = label(child), attr = child.attributes;
      if (!position) {
        appendSegments(flow, marker(child, ctx, 'cell coordinates unavailable; source content follows'), ctx);
        appendSegments(flow, segments(child, ctx, next), ctx); continue;
      }
      if (position.row !== previousRow) {
        appendSegments(flow, [{ text: `[Row ${position.row}]`, ids: [object.sourceId], generated: true }], ctx);
        previousRow = position.row;
      }
      const parts = cellParts.get(child.sourceId)!;
      const continuation = ['continue', 'continuation', 'vMerge-continue'].includes(String(attr.merge));
      const anchor = continuation ? cells.find(cell => {
        const span = label(cell);
        return span && !['continue', 'continuation', 'vMerge-continue'].includes(String(cell.attributes.merge))
          && span.row < position.row && span.row + span.rowSpan > position.row
          && span.column <= position.column && span.column + span.columnSpan > position.column;
      }) : undefined;
      const anchorPosition = anchor ? label(anchor) : undefined;
      const range = `r${position.row}c${position.column}` + (position.rowSpan > 1 || position.columnSpan > 1
        ? `:r${position.row + position.rowSpan - 1}c${position.column + position.columnSpan - 1}` : '');
      const cellStart = flow.lineCount + 1;
      if (continuation) {
        const source = anchorPosition ? `; merged from r${anchorPosition.row}c${anchorPosition.column}` : '; anchor unresolved';
        appendSegments(flow, [{ text: `[merge continuation ${range}${source}]`, ids: [child.sourceId], generated: true }], ctx);
      }
      let pending: Segment[] = [];
      const path = `${child.route}/reading.txt`;
      const flush = () => {
        const raw = pending.map(part => part.text).join('');
        const width = ctx.options.maxTableRowBytes === Number.MAX_SAFE_INTEGER ? Number.MAX_SAFE_INTEGER : ctx.width;
        const nominal = Math.min(ctx.options.grid?.maxCellCharacters ?? 1024, width - 64);
        const limit = Math.min(width, Math.max(nominal, range.length + path.length + 24));
        const token = tableCellRecord(range, raw, limit, path, atomicSegments(pending));
        appendLine(flow, token.text, ctx);
        const addresses: string[] = [];
        if (token.cut) {
          addresses.push(ref(ctx, path, 'Full rich cell', 'cell'));
          alert(ctx, 'WORD_CELL_PREVIEW', `${child.route}: cell is a bounded preview; full rich cell is available.`,
            'warning', { sourceIds: [child.sourceId] });
        }
        for (const part of pending) {
          if (part.resourceLink && token.text.includes(quoteCell(part.text).slice(1, -1))) {
            addresses.push(...resourceLinkUris(part.resourceLink));
          }
        }
        if (addresses.length && flow.referenceLines) flow.referenceLines.set(flow.lineCount, addresses);
        pending = [];
      };
      for (const part of parts) {
        if (!part.tableBlock) {
          pending.push(part);
          continue;
        }
        if (pending.length || flow.lineCount < cellStart) flush();
        appendSegments(flow, [part], ctx);
      }
      if (pending.length || flow.lineCount < cellStart) flush();
      for (const sourceId of new Set([child.sourceId, ...parts.flatMap(part => part.ids)])) {
        const source = ctx.objects.get(sourceId)!;
        flow.spans.push({ sourceId, route: source.route, locator: source.locator, startLine: cellStart, endLine: flow.lineCount, precision: 'block' });
      }
    }
  };
  walk(object);
  flow.spans.push({ sourceId: object.sourceId, route: object.route, locator: object.locator, startLine, endLine: flow.lineCount, precision: 'block' });
  flow.generated.push({ startLine, endLine: flow.lineCount, reason: 'table source row and cell coordinates; source spans retain inline and block precision' });
  if (!flow.mapOnly) flow.blocks.push({ blockId: object.sourceId, startLine, endLine: flow.lineCount, label: object.route, mapping: 'source-table-row-records', locations: [{ table: object.route, coordinateSpace: 'word-source-grid' }] });
}

function emitObject(object: WordObject, ctx: Context, flow: Flow, stack = new Set<string>()) {
  if (excluded(object) && !ctx.options.review) {
    appendSegments(flow, segments(object, ctx, stack), ctx); return;
  }
  if (object.kind === 'table') { emitTable(object, ctx, flow, stack); return; }
  if (object.kind === 'paragraph' || object.sourceId === ctx.fieldScope || object.childIds.length === 0 || nontext.has(object.kind)) {
    const startLine = flow.lineCount + 1;
    const parts = segments(object, ctx, stack);
    appendSegments(flow, parts, ctx);
    if (!flow.mapOnly && flow.lineCount >= startLine) {
      const heading = hasHeading(parts, object);
      flow.blocks.push({
        blockId: object.sourceId, startLine, endLine: flow.lineCount, label: object.route,
        ...(heading ? { heading: true } : {}), mapping: 'source-order',
        knownLoss: ctx.knownLossSourceIds.has(object.sourceId),
      });
    }
    return;
  }
  if (stack.has(object.sourceId) || stack.size >= 128) fail('Word source traversal is cyclic or too deep.');
  for (const id of object.childIds) emitObject(ctx.objects.get(id)!, ctx, flow, new Set(stack).add(object.sourceId));
}
function flowFor(ids: string[], ctx: Context, plain?: ReadonlyMap<number, readonly string[]>) {
  const flow = newFlow();
  if (!plain?.size) {
    for (const id of ids) emitObject(ctx.objects.get(id)!, ctx, flow);
    return flow;
  }
  for (let i = 0; i <= ids.length; i++) {
    const lines = plain.get(i);
    if (lines) for (const line of lines) appendLine(flow, line, ctx);
    if (i < ids.length) emitObject(ctx.objects.get(ids[i]!)!, ctx, flow);
  }
  return flow;
}
function rootIds(ctx: Context) {
  const ids = ctx.graph.stories.filter(story => story.kind === 'body').flatMap(story => story.rootIds);
  const anchored = new Set(ctx.graph.objects.flatMap(object => typeof object.attributes.storyRef === 'string' ? [object.attributes.storyRef] : []));
  for (const story of ctx.graph.stories) if (story.kind === 'textbox' && !anchored.has(story.id)
    && !(typeof story.attributes?.anchorId === 'string' && ctx.objects.has(story.attributes.anchorId))
    && (ctx.options.review || story.attributes?.excludedFromDefault !== true && story.attributes?.excluded !== true)) ids.push(...story.rootIds);
  return ids;
}
function sourceMapSource(object: WordObject): WordSourceMap['sources'][number] {
  const { heading, numbering, level } = paragraphSemantics(object), style = record(object.attributes.style) ? object.attributes.style : object.attributes;
  return { sourceId: object.sourceId, route: object.route, locator: object.locator, disposition: String(object.attributes.disposition ?? 'structural'),
    ...(object.kind === 'paragraph' ? { semantics: { ...(typeof style.styleId === 'string' ? { styleId: style.styleId } : {}), ...(heading ? { headingLevel: heading } : {}), ...(numbering ? { listLevel: level, numbering } : {}) } } : {}) };
}
function sourceMapValue<Spans, Sources>(projection: string, spans: Spans, sources: Sources, generated: WordSourceMap['generated']) {
  return { schemaVersion: WORD_PROJECTION_VERSION, projection, characterUnit: 'unicode-scalar', spans, sources, generated } as const;
}
function sourceMap(ctx: Context, flow: Flow, projection: string): WordSourceMap {
  return sourceMapValue(projection, flow.spans, ctx.graph.objects.map(sourceMapSource), flow.generated);
}

function* sourceMapSpans(ctx: Context, flow: Flow): Generator<WordSourceSpan> {
  for (const id of rootIds(ctx)) {
    emitObject(ctx.objects.get(id)!, ctx, flow);
    yield* flow.spans;
    flow.spans.length = 0;
  }
}
function* sourceMapSources(graph: WordGraph) {
  for (const object of graph.objects) yield sourceMapSource(object);
}
export const WORD_ALERT_LINE_RANGE_CAP = 64;
function referenceRanges(ctx:Context, spans:WordSourceSpan[]) {
  const ranges = new Map<string, LineRange[]>();
  if (!ctx.refRoutes.size) return ranges;
  const stories = new Map<string, WordGraph['stories'][number]>();
  for (const story of ctx.graph.stories) if (!stories.has(story.route)) stories.set(story.route, story);
  const anchors = new Map<string, string[]>();
  for (const object of ctx.graph.objects) if (typeof object.attributes.storyRef === 'string') {
    const list = anchors.get(object.attributes.storyRef);
    if (list) list.push(object.sourceId); else anchors.set(object.attributes.storyRef, [object.sourceId]);
  }
  const references = new Map<string, Set<string>>();
  for (const [uri, route] of ctx.refRoutes) {
    const base = route.slice(0,route.lastIndexOf('/')), owner = ctx.routes.get(base), story = stories.get(base);
    const owners = ctx.markerOwners.get(uri) ?? (owner ? [owner.sourceId] : story ? anchors.get(story.id) ?? story.rootIds : []);
    for (const id of owners) {
      const values = references.get(id);
      if (values) values.add(uri); else references.set(id, new Set([uri]));
    }
  }
  for (const span of spans) for (const uri of references.get(span.sourceId) ?? []) {
    const range = lineRange(span.startLine, span.endLine), list = ranges.get(uri);
    if (list) list.push(range); else ranges.set(uri, [range]);
  }
  return ranges;
}
function alertRanges(ctx: Context, spans: WordSourceSpan[]) {
  const ranges = new Map<string, LineRange[]>();
  if (!ctx.alertSources.size) return ranges;
  const named = new Map<string, string[]>();
  for (const [key, sourceIds] of ctx.alertSources) for (const id of sourceIds) {
    const keys = named.get(id);
    if (keys) keys.push(key); else named.set(id, [key]);
  }
  const resolved = new Map<string, string[]>();
  const keysOf = (sourceId: string): string[] => {
    const path: string[] = [];
    let id: string | null | undefined = sourceId, inherited: string[] = [];
    while (id) {
      const known = resolved.get(id);
      if (known) { inherited = known; break; }
      path.push(id);
      id = ctx.objects.get(id)?.parentId;
    }
    for (const item of path.reverse()) {
      const own = named.get(item);
      inherited = own ? [...inherited, ...own] : inherited;
      resolved.set(item, inherited);
    }
    return inherited;
  };
  for (const span of spans) for (const key of keysOf(span.sourceId)) {
    const range = lineRange(span.startLine, span.endLine), list = ranges.get(key);
    if (list) list.push(range); else ranges.set(key, [range]);
  }
  return ranges;
}
function storedAlerts(ctx: Context, spans?: WordSourceSpan[], cap = WORD_ALERT_LINE_RANGE_CAP): ResourceAlert[] {
  const ranges = spans ? alertRanges(ctx, spans) : new Map<string, LineRange[]>();
  return [...ctx.alerts].map(([key, value]) => {
    const lines = mergeRanges(ranges.get(key) ?? []);
    return lines.length && lines.length <= cap ? { ...value, lines } : value;
  });
}
function storedReferences(ctx: Context, ranges: Map<string, LineRange[]>): ResourceReference[] {
  return [...ctx.refs.values()].map(reference => {
    const lines = mergeRanges(ranges.get(reference.uri ?? reference.label) ?? []);
    return lines.length ? { ...reference, inline: true, lines } : { ...reference, inline: false };
  });
}
function textResource(lines: string[], ctx: Context, raw?: unknown, blocks?: LineBlock[], spans?:WordSourceSpan[],
  printed?: Map<string, LineRange[]>, alertRangeCap?: number): TextResource {
  const known=spans ? spans.some(span=>sourceKnownLoss(ctx,span.sourceId)) : textKnownLoss(ctx);
  const ranges = spans ? referenceRanges(ctx, spans) : printed ?? new Map<string, LineRange[]>();
  return { type: 'text', lines, references: storedReferences(ctx, ranges), alerts: storedAlerts(ctx, spans, alertRangeCap), semanticQuality:known?'known-loss':'not-verified', ...(blocks ? { blocks } : {}), ...(raw !== undefined ? { raw } : {}), sealed: true, representation: WORD_PROJECTION_VERSION };
}
interface PrintedEntry { text: string; uris?: (string | undefined)[] }
function printedLines(entries: PrintedEntry[], ctx: Context) {
  const lines = boundedText(entries.map(entry => entry.text).join('\n'), ctx), printed = new Map<string, LineRange[]>();
  let next = 1;
  for (const [index, entry] of entries.entries()) {
    const last = index === entries.length - 1;
    const count = escapeWordText(last ? entry.text : `${entry.text}\n`).split('\n').length - (last ? 0 : 1);
    for (const uri of entry.uris ?? []) {
      if (uri === undefined) continue;
      const range = lineRange(next, next + count - 1), list = printed.get(uri);
      if (list) list.push(range); else printed.set(uri, [range]);
    }
    next += count;
  }
  return { lines, printed };
}
function boundedText(text: string, ctx: Context) {
  const wrapped = escapeWordText(text).split('\n');
  if (wrapped.length > ctx.maxLines || Buffer.byteLength(wrapped.join('\n')) > ctx.maxBytes) fail('Word resource exceeds its byte or line budget.', true);
  return wrapped;
}
function boundedJsonLines(raw: unknown, maxLines: number, maxBytes: number, recordArrays: boolean): string[] {
  const lines: string[] = [];
  let bytes = 0;
  for (const line of escapedJsonLines(raw, recordArrays)) {
    bytes += Buffer.byteLength(line) + (lines.length ? 1 : 0);
    if (lines.length >= maxLines || bytes > maxBytes) fail('Word resource exceeds its byte or line budget.', true);
    lines.push(line);
  }
  return lines;
}
function* escapedJsonLines(raw: unknown, recordArrays = false): Generator<string> {
  for (const line of jsonLines(raw, recordArrays)) yield escapeLine(line, { keepTab: true, embedded: true });
}

export function projectWordEvidence(graph: WordGraph, route: WordEvidenceRoute, options: WordProjectionOptions) {
  const ctx = context(graph, route === 'source-map.json'
    ? { ...options, maxLines: Number.MAX_SAFE_INTEGER, maxOutputBytes: Number.MAX_SAFE_INTEGER } : options);
  const flow = newFlow(true);
  const raw = route === 'data.json' ? graph : sourceMapValue('body/reading.txt',
    new JsonArray(sourceMapSpans(ctx, flow)), new JsonArray(sourceMapSources(graph)), flow.generated);
  return { value: raw, summary: () => textResource([], ctx) };
}
function jsonResource(raw: unknown, ctx: Context): TextResource {
  return textResource(boundedJsonLines(raw, ctx.maxLines, ctx.maxBytes, false), ctx, raw);
}
export function projectWordMetadata(head: WordMetadataHead, options: WordProjectionOptions, knownLoss: boolean): TextResource {
  const raw = { schemaVersion: head.schemaVersion, source: head.source, stories: head.stories.map(({ rootIds, ...story }) => ({ ...story, rootCount: rootIds.length })),
    normalization: head.normalization, projectionVersion: WORD_PROJECTION_VERSION };
  return { type: 'text', lines: boundedJsonLines(raw, options.maxLines ?? WORD_VIEW_MAX_LINES, options.maxOutputBytes ?? DEFAULT_MAX_BYTES, true),
    raw, references: [], alerts: [], semanticQuality: knownLoss ? 'known-loss' : 'not-verified', sealed: true, representation: WORD_PROJECTION_VERSION };
}
function visualOnly(object: WordObject, ctx: Context) {
  const rep = reading(object, ctx);
  return !excluded(object) && object.attributes.disposition !== 'metadata'
    && ['picture', 'object', 'ole'].includes(object.kind) && !(rep && content(rep)?.trim());
}
function sourceKnownLoss(ctx: Context, id: string) {
  const index=ctx.lossEvidence;
  if(index.sources.has(id))return true;
  if(index.complete||index.checked.has(id))return false;
  index.checked.add(id);
  const object=ctx.objects.get(id);
  if(object&&object.attributes.disposition!==undefined&&['blocking','degraded'].includes(readingImpact(object,ctx))) {
    index.sources.add(id);return true;
  }
  return false;
}
function completeKnownLoss(ctx: Context) {
  const index=ctx.lossEvidence;
  if(!index.complete) {
    for(const id of ctx.objects.keys())sourceKnownLoss(ctx,id);
    index.complete=true;
    index.checked.clear();
  }
  return index;
}
function textKnownLoss(ctx: Context) {
  const index=completeKnownLoss(ctx);
  if(index.textKnown===undefined) {
    index.textKnown=false;
    for(const id of index.sources)if(ctx.objects.has(id)){index.textKnown=true;break;}
  }
  return index.textKnown;
}

export function wordMetadataKnownLoss(graph: WordGraph, options: WordProjectionOptions): boolean {
  return textKnownLoss(context(graph, options));
}
function knownLossEvidence(ctx: Context, ids?: Set<string>) {
  if(ids) {
    const evidence=new Set<string>();
    for(const id of ids)if(sourceKnownLoss(ctx,id))evidence.add(`source:${id}`);
    return evidence;
  }
  const index=completeKnownLoss(ctx);
  return index.all??=new Set([...index.sources].map(id=>`source:${id}`).concat([...index.unowned]));
}
function visibleSourceIds(roots: string[], ctx: Context) {
  const ids = new Set<string>();
  const visit = (id: string) => {
    if (ids.has(id)) return;
    const object = ctx.objects.get(id)!;
    if (excluded(object)) return;
    ids.add(id);
    if (typeof object.attributes.storyRef === 'string') {
      const story = ctx.stories.get(object.attributes.storyRef);
      if (story && (story.kind === 'textbox' || shortNoteContent(story, ctx))) story.rootIds.forEach(visit);
      return;
    }
    if (reading(object, ctx) || nontext.has(object.kind)) return;
    object.childIds.forEach(visit);
  };
  roots.forEach(visit);
  return ids;
}
function textReadingBoundary(ctx: Context) {
  const bodyIds = visibleSourceIds(rootIds(ctx), ctx);
  const externalIds = new Set<string>();
  const visual = ctx.graph.objects.filter(object => bodyIds.has(object.sourceId) && visualOnly(object, ctx));
  const drawingsNotExtracted = ctx.graph.objects.filter(object => bodyIds.has(object.sourceId)
    && (ctx.issuesByOwner.get(object.sourceId) ?? []).some(issue => issue.code === 'DRAWING_CONTENT_UNSUPPORTED')).length;
  const characters = (ids: Set<string>) => [...ids].reduce((count, id) => {
    const object = ctx.objects.get(id)!, rep = reading(object, ctx);
    return count + (object.attributes.generatedDiagnostic === true ? 0 : Array.from(rep ? content(rep) ?? '' : '').length);
  }, 0);
  const stories = ctx.graph.stories.filter(story => story.kind !== 'body' && story.attributes?.excluded !== true && story.attributes?.excludedFromDefault !== true).map(story => {
    const ids = visibleSourceIds(story.rootIds, ctx);
    const outside = new Set([...ids].filter(id => !bodyIds.has(id)));
    for (const id of outside) externalIds.add(id);
    return { id: story.id, kind: story.kind, route: `${story.route}/reading.txt`,
      admittedReadingCharacterCount: characters(ids), outsideBodyReadingCharacterCount: characters(outside),
      includedInBody: outside.size === 0,
      outsideBodyResponsibilityCount: [...outside].filter(id => {
        const disposition = ctx.objects.get(id)!.attributes.disposition;
        return disposition !== undefined && disposition !== 'metadata';
      }).length };
  });
  return { scope: 'document-body', characterUnit: 'unicode-scalar', characterBasis: 'admitted source reading text; excludes generated markers and structural separators',
    drawingsNotExtracted, visualOnlyObjectCount: visual.length,
    visualOnlyByKind: Object.fromEntries(['picture','object','ole'].map(kind => [kind, visual.filter(object => object.kind === kind).length])),
    savedPreviewAvailableCount: visual.filter(object => previewAsset(object, ctx)).length, visualPixelsIncluded: false,
    imageContentSemantics: 'not-inferred', externalStoryCount: stories.filter(story => story.outsideBodyReadingCharacterCount > 0 || story.outsideBodyResponsibilityCount > 0).length,
    externalStoryCharacterCount: characters(externalIds), stories };
}
function coverage(ctx: Context) {
  const responsibilities = ctx.graph.objects.filter(object => object.attributes.disposition !== undefined);
  const counts: Record<string, number> = {};
  for (const object of responsibilities) {
    const rep = reading(object, ctx);
    const key = excluded(object) ? 'excluded' : rep?.sourceCoverage === 'partial' ? 'unresolved' : rep ? 'represented' : String(object.attributes.disposition ?? 'unresolved');
    counts[key] = (counts[key] ?? 0) + 1;
  }
  const impacts = emptyReadingImpact();
  for (const object of responsibilities) impacts[readingImpact(object, ctx)]++;
  const knownLossCount = knownLossEvidence(ctx).size;
  return { ...ctx.graph.coverage, sourceObjectCount: ctx.graph.objects.length, storyCount: ctx.graph.stories.length,
    sourceDispositions: ctx.graph.coverage?.sourceDispositions ?? ctx.graph.coverage?.dispositions, responsibilityCount: responsibilities.length, dispositions: counts, projectionDispositions: counts,
    accountingBasis: 'projected-source-responsibility', knownLossCount, knownLossCountBasis: 'distinct affected source objects plus unowned explicit loss issues',
    reportedKnownLossIssueCount: ctx.graph.issues.filter(issue => issue.knownLoss === true).length,
    unexplainedPartCount: ctx.graph.coverage?.unexplainedPartCount ?? null,
    unexplainedPartCountBasis: 'package-part-inventory; independent of projected content dispositions',
    readingImpact: impacts,
    textReadingBoundary: textReadingBoundary(ctx),
    knownErrorRepresentations: ctx.graph.representations.filter(rep => rep.correctness === 'known-error').length,
    semanticQuality: knownLossCount > 0 ? 'known-loss' : 'not-independently-verified',
    semanticQualityBasis: 'knownLossCount; visual-only content with available previews is deferred without inferring semantic loss',
    mappingPrecision: 'unicode-scalar-inline; block-table-grid', visualPixelsIncluded: false };
}
function readingImpact(object: WordObject, ctx: Context): 'blocking' | 'degraded' | 'deferred-visual' | 'none' {
  if (excluded(object) || object.attributes.disposition === 'metadata') return 'none';
  const rep = reading(object, ctx);
  if (rep) return rep.sourceCoverage === 'partial' ? 'degraded' : 'none';
  if (visualOnly(object, ctx)) {
    if (!previewAsset(object, ctx)) return 'blocking';
    const mathDeclared = Array.isArray(object.attributes.objects) && object.attributes.objects.some(entry => record(entry)
      && typeof entry.progId === 'string' && /equation|mathtype/i.test(entry.progId));
    const mathCode = (code: string, declared = mathDeclared) => /^(?:MTEF_|OMML_|AXMATH_|MATH_|EQ_FIELD_)/.test(code)
      && (!['MTEF_STREAM_MISSING','MTEF_SOURCE_UNAVAILABLE'].includes(code) || declared);
    const failed = (ctx.issuesByOwner.get(object.sourceId) ?? []).some(issue => issue.knownLoss || mathCode(issue.code))
      || reps(object, ctx).some(rep => rep.correctness === 'known-error' || rep.sourceCoverage === 'partial')
      || Array.isArray(object.attributes.embeddedMath) && object.attributes.embeddedMath.some(entry => record(entry)
        && (typeof entry.code === 'string' && mathCode(entry.code, mathDeclared || typeof entry.progId === 'string' && /equation|mathtype/i.test(entry.progId))
          || Array.isArray(entry.diagnostics) && entry.diagnostics.length > 0));
    return failed ? 'degraded' : 'deferred-visual';
  }
  if (object.attributes.disposition !== 'unresolved' && !(object.kind === 'field' && object.attributes.resultStatus === 'missing')) return 'none';
  return previewAsset(object, ctx) ? 'degraded' : 'blocking';
}
function recoveryRoutes(object: WordObject, ctx: Context) {
  const routes: { route: string; kind: string; containsPayload: 'verified' | 'unverified'; mapping: string }[] = [];
  const rep = reading(object, ctx), instruction = object.attributes.instruction;
  if (rep && content(rep)?.trim()) routes.push({route: `${object.route}/${rep.kind === 'latex' || typeof rep.latex === 'string' ? 'latex.txt' : 'reading.txt'}`, kind: 'representation', containsPayload: 'verified', mapping: 'source-object'});
  if (object.kind === 'paragraph' && paragraphSemantics(object).numbering?.status === 'unresolved') routes.push({route: `${object.route}/data.json`, kind: 'numbering-context', containsPayload: 'verified', mapping: 'source-object'});
  if (typeof instruction === 'string' && instruction.trim()) routes.push({route: `${object.route}/data.json`, kind: 'field-instruction', containsPayload: 'verified', mapping: 'source-object'});
  if (Array.isArray(object.attributes.embeddedSources) && object.attributes.embeddedSources.length) {
    const available = object.attributes.embeddedSources.some(item => record(item) && (item.encoding === 'base64' && typeof item.data === 'string' && item.data.length > 0
      || item.encoding === 'package-part' && typeof item.part === 'string'));
    routes.push({route: `${object.route}/data.json`, kind: 'embedded-source', containsPayload: available ? 'verified' : 'unverified', mapping: 'source-object'});
  }
  if (previewAsset(object, ctx)) routes.push({route: `${object.route}/preview.png`, kind: 'saved-preview', containsPayload: 'unverified', mapping: 'saved-source-preview'});
  routes.push({route: 'layout/index.txt', kind: 'document-layout', containsPayload: 'unverified', mapping: 'unknown'});
  return routes;
}
function dataFor(object: WordObject, ctx: Context) {
  if (object.kind === 'table' && !ctx.tableContracts.has(object.sourceId)) emitTable(object, ctx, newFlow(), new Set());
  return { schemaVersion: 'word-object-v1', object, representations: reps(object, ctx), issues: ctx.graph.issues.filter(issue => (issue.sourceId ?? issue.ownerId) === object.sourceId || object.issueIds.includes(issue.id)),
    ...(object.kind === 'table' ? { table: wordTableEvidence(object, ctx) } : {}),
    readingImpact: readingImpact(object, ctx), ...(visualOnly(object, ctx) ? { textReadingBoundary: { kind: 'visual-only', visualPixelsIncluded: false, savedPreviewAvailable: !!previewAsset(object, ctx), contentSemantics: 'not-inferred' } } : {}), recovery: recoveryRoutes(object, ctx),
    children: object.childIds.map(id => ({ sourceId: id, route: ctx.objects.get(id)!.route })),
    sourceEvidence: !hasSourceXml(object) ? { state: 'unavailable' } : { state: 'ready', kind: object.attributes.sourceXmlKind, completeness: object.attributes.sourceXmlCompleteness ?? 'full-subtree', byteIdenticalToSource: false, route: `${object.route}/source.xml` } };
}
function recovery(object: WordObject, ctx: Context) {
  const routes = recoveryRoutes(object, ctx), primary = routes[0]!, route = primary.route;
  const targets = routes.map(item => ({...item, uri: ref(ctx, item.route, item.kind, item.kind === 'saved-preview' ? 'image' : item.route.endsWith('.json') ? 'data' : 'text')}));
  const target = targets[0]!.uri;
  const source = hasSourceXml(object) ? ref(ctx, `${object.route}/source.xml`, 'Reserialized source fragment', 'source') : undefined;
  const reasons=conversionReasons(object,ctx);
  const sourceData=Array.isArray(object.attributes.embeddedSources) ? object.attributes.embeddedSources.filter(record) : [];
  const data = ref(ctx, `${object.route}/data.json`, 'Object details', 'data');
  const evidence=sourceData.map(item=>`Embedded source: ${String(item.part)}; ${String(item.bytes)} bytes; SHA-256 ${String(item.sha256)}; ${item.encoding==='base64' ? 'exact bytes in embeddedSources[].data (base64) in object data.json' : item.encoding==='package-part' ? 'exact bytes are this part of the source package and are copied into object/document export bundles' : String(item.reason ?? 'retained in original package')}`);
  const plain = (text: string): PrintedEntry => ({ text });
  const body = printedLines([plain(`Source object: ${object.route}`), ...reasons.map(reason=>plain(`Conversion: ${reason}`)), ...evidence.map(plain),
    plain('Document layout is an unverified fallback; object-to-page mapping is unknown and rendering may omit this object.'),
    ...(typeof object.attributes.instruction === 'string' && object.attributes.instruction.trim() ? [plain('Field instruction is retained in object.attributes.instruction in data.json; it is not executed.')] : []),
    { text: `Executable recovery: read ${JSON.stringify({ file_path: target })}`, uris: [target] },
    ...targets.map(item => ({ text: `${item.kind}: read ${JSON.stringify({file_path:item.uri})}; payload=${item.containsPayload}; mapping=${item.mapping}`, uris: [item.uri] })),
    { text: `Object details: ${data}`, uris: [data] },
    { text: `Source evidence: ${source ? source + ' (reserialized fragment, not original byte slice)' : 'unavailable'}`, uris: [source] }], ctx);
  return textResource(body.lines, ctx, { sourceId: object.sourceId, target: route, mapping: primary.mapping, routes: targets, reasons, embeddedSources:sourceData.map(({data,...metadata})=>metadata) }, undefined, undefined, body.printed);
}
export function compareWordIssueGroups(a: { impact?: AlertImpact; count?: number; code: string },
  b: { impact?: AlertImpact; count?: number; code: string }): number {
  const rank = (impact?: AlertImpact) => impact === 'blocking' ? 0 : impact === 'degraded' ? 1 : impact === 'deferred-visual' ? 2 : 3;
  return rank(a.impact) - rank(b.impact) || (b.count ?? 0) - (a.count ?? 0) || a.code.localeCompare(b.code);
}

function issueSummary(ctx: Context) {
  const loss = knownLossEvidence(ctx);
  const groups = new Map<string, {code: string; count: number; sourceIds: Set<string>; lossEvidence: Set<string>; reportedKnownLossIssueCount: number; impact: AlertImpact; message: string; severity: string}>();
  for (const issue of ctx.graph.issues) {
    const id = issue.sourceId ?? issue.ownerId, object = id ? ctx.objects.get(id) : undefined;
    const metadata = /^(?:THEME_FONT_|STYLE_|PACKAGE_PART_|DRAWING_LAYOUT_)/.test(issue.code);
    const impact: AlertImpact = issue.knownLoss ? 'blocking' : metadata ? 'none' : object ? readingImpact(object, ctx) : 'none';
    const key = `${impact}:${issue.severity ?? 'warning'}:${issue.code}`;
    const group = groups.get(key) ?? {code: issue.code, count: 0, sourceIds: new Set<string>(), lossEvidence: new Set<string>(), reportedKnownLossIssueCount: 0, impact, message: issue.message, severity: issue.severity ?? 'warning'};
    group.count++; if (id) group.sourceIds.add(id); if (issue.knownLoss) group.reportedKnownLossIssueCount++;
    const evidence = id ? `source:${id}` : `issue:${issue.id}`;
    if (impact !== 'none' && loss.has(evidence)) group.lossEvidence.add(evidence);
    groups.set(key, group);
  }
  return [...groups.values()].sort(compareWordIssueGroups)
    .map(({sourceIds,lossEvidence,...group}) => ({...group, knownLossCount: lossEvidence.size, sourceIds: [...sourceIds]}));
}
function sourceAlerts(ctx: Context) {
  for (const group of issueSummary(ctx)) {
    alert(ctx, group.code, `Source issue ${group.code}; see issues.txt.`, group.severity,
      { impact: group.impact, count: group.count, source: `issues.txt#${group.impact}-${group.severity}`,
        sourceIds: group.sourceIds });
  }
}
function indexResource(ctx: Context) {
  const lines = ['Word source content index', `Body: ${ctx.options.uri('body/reading.txt')}`, `Issues: ${ctx.options.uri('issues.txt')}`, `Coverage: ${ctx.options.uri('coverage.json')}`];
  for (const story of ctx.graph.stories) lines.push(`Story ${story.kind}: ${ctx.options.uri(`${story.route}/reading.txt`)} (${story.rootIds.length} source roots)`);
  for (const object of ctx.graph.objects) if (!['text', 'run', 'row'].includes(object.kind)) lines.push(`${object.kind}: ${ctx.options.uri(`${object.route}/data.json`)}`);
  lines.push('URI numbering identifies source occurrences; it is not a source display label.');
  return textResource(boundedText(lines.join('\n'), ctx), ctx);
}
function publicResource(route: string, ctx: Context, body?: Flow): PublishedResource | null {
  if (ctx.assets.has(route)) return ctx.assets.get(route)!;
  if (route === '' || route === 'reading.txt' || route === 'body/reading.txt') {
    const flow = body ?? flowFor(rootIds(ctx), ctx); return textResource(flow.lines, ctx, ctx.graph, flow.blocks,flow.spans);
  }
  if (route === 'index.txt') return indexResource(ctx);
  if (route === 'data.json') return jsonResource(ctx.graph, ctx);
  if (route === 'meta.json') return projectWordMetadata(ctx.graph, ctx.options, textKnownLoss(ctx));
  if (route === 'coverage.json') return jsonResource(coverage(ctx), ctx);
  if (route === 'source-map.json') return jsonResource(sourceMap(ctx, body ?? flowFor(rootIds(ctx), ctx), 'body/reading.txt'), ctx);
  if (route === 'issues.txt' || route === 'diagnostics.txt') {
    const summary = issueSummary(ctx);
    const lines = [`Source issues: ${ctx.graph.issues.length}; grouped by reading impact and code.`,
      ...summary.map(group => `${group.impact} ${group.severity} ${group.code}: ${group.count} occurrences; ${group.sourceIds.length} source objects`), '', 'Details:',
      ...ctx.graph.issues.map(issue => {
        const id = issue.sourceId ?? issue.ownerId ?? 'document', object = ctx.objects.get(id);
        return `${issue.severity ?? 'warning'} ${issue.code} ${id}${object ? ` [${object.route}; nodePath=${JSON.stringify(object.locator.nodePath ?? null)}]` : ''}: ${issue.message}`;
      })];
    return textResource(boundedText(lines.join('\n'), ctx), ctx, {summary, issues: ctx.graph.issues, ...(route === 'diagnostics.txt' ? {diagnostics: ctx.graph.diagnostics, coverage: coverage(ctx)} : {})});
  }
  if (route === 'issues.jsonl') return textResource(boundedText(ctx.graph.issues.map(issue => JSON.stringify(issue)).join('\n'), ctx), ctx, ctx.graph.issues);
  if (route === 'review/changes.json') return jsonResource(ctx.graph.objects.filter(object => excluded(object) || object.attributes.revision).map(object => ({ sourceId: object.sourceId, route: object.route, attributes: object.attributes })), ctx);
  if (route === 'review/reading.txt') {
    const reviewCtx = { ...ctx, options: { ...ctx.options, review: true } }, flow = flowFor(rootIds(ctx), reviewCtx);
    return textResource(flow.lines, reviewCtx, { graph: ctx.graph, projection: 'review' }, flow.blocks,flow.spans);
  }
  if (route === 'layout/index.txt') return textResource(boundedText('Document layout has not been materialized. Request this resource through the Office layout provider; object-to-page correspondence remains unknown.', ctx), ctx, { state: 'not-requested', materialize: 'document-layout', mapping: 'unknown' });
  const story = ctx.graph.stories.find(story => route === `${story.route}/reading.txt`);
  if (story) { const flow = flowFor(story.rootIds, ctx); return textResource(flow.lines, ctx, { story, sourceIds: story.rootIds }, flow.blocks,flow.spans); }
  const slash = route.lastIndexOf('/'), base = route.slice(0, slash), leaf = route.slice(slash + 1), object = ctx.routes.get(base);
  if (!object) return null;
  if (leaf === 'preview.png') return previewAsset(object, ctx) ?? null;
  if (leaf === 'data.json') return jsonResource(dataFor(object, ctx), ctx);
  if (leaf === 'source.xml') {
    const xml=ctx.options.sourceXml?.get(object.sourceId);
    if(xml===undefined)return null;
    const boundaries=object.attributes.sourceXmlKind==='reserialized-bookmark-range';
    const label=boundaries?'Reserialized bookmark boundaries in a generated range wrapper; original EQ instruction is in data.json':'Reserialized source subtree; not byte-identical to original part';
    return textResource(boundedText(`[${label}]\n${xml}`,ctx),ctx,{text:xml,sourceId:object.sourceId,locator:object.locator,
      kind:boundaries?'reserialized-bookmark-range':'reserialized-subtree',byteIdenticalToSource:false});
  }
  if (leaf === 'recovery.txt') return recovery(object, ctx);
  if (leaf === 'latex.txt') {
    const rep = reading(object, ctx);
    if (!rep || !(rep.kind === 'latex' || typeof rep.latex === 'string')) throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', 'No LaTeX representation exists for this source object; inspect its source and recovery resources.', { stage: 'project-word', reason: 'word-latex-unavailable' });
    if (excluded(object)) alert(ctx,'MATH_EXCLUDED_SOURCE','This LaTeX describes stored math excluded from the current reading view; enclosing field instructions were not evaluated.');
    return textResource(boundedText(content(rep)!, ctx), ctx, { sourceId: object.sourceId, representation: rep });
  }
  if (leaf === 'candidate.txt') {
    const candidates = reps(object, ctx).filter(rep => content(rep) !== undefined && (!isAdmittedWordRepresentation(rep) || rep.role === 'candidate'));
    return textResource(boundedText(candidates.length ? candidates.map(rep => `[Diagnostic candidate ${rep.id}; admission=${rep.admission}; correctness=${rep.correctness ?? 'not-independently-verified'}; excluded from normal reading]\n${content(rep)}`).join('\n\n') : 'No diagnostic candidate was generated.', ctx), ctx, { sourceId: object.sourceId, candidates });
  }
  if (leaf === 'reading.txt' || leaf === 'grid.txt') {
    if (leaf === 'grid.txt' && object.kind !== 'table') return null;
    if (object.kind === 'field') ctx.fieldScope = object.sourceId;
    const flow = newFlow(); emitObject(object, ctx, flow);
    return textResource(flow.lines, ctx, dataFor(object, ctx), flow.blocks,flow.spans);
  }
  if (leaf === 'table.html' && object.kind === 'table') {
    const { markup, printed } = htmlWithReferences(object, ctx);
    return textResource(boundedText(markup, ctx), ctx, { text: markup, sourceId: object.sourceId },
      undefined, undefined, printed);
  }
  return null;
}

export function projectWordCoverage(graph: WordGraph, options: WordProjectionOptions) {
  return coverage(context(graph, options));
}
export type WordCoverage = ReturnType<typeof coverage>;

export function projectWordResource(graph: WordGraph, route: string, options: WordProjectionOptions): PublishedResource | null {
  return publicResource(route, context(graph, options));
}

export function wordResourceProjector(graph: WordGraph, options: WordProjectionOptions) {
  const indexed = context(graph, options);
  return (route: string): PublishedResource | null => publicResource(route, {...indexed,
    refs:new Map(), alerts:new Map(), alertSources:new Map(), requests:new Set(), resourceMarkers:new Map(),
    tableContracts:new Map(), refRoutes:new Map(), markerOwners: new Map(), shortNotes: new Map()});
}

function readingContext(graph: WordGraph, options: WordProjectionOptions, plain?: ReadonlyMap<number, readonly string[]>) {
  const ctx = context(graph, options);
  sourceAlerts(ctx);
  const sourceAlertCount = ctx.alerts.size;
  const body = flowFor(rootIds(ctx), ctx, plain);
  const readingAlertCount = ctx.alerts.size;
  const bodyReferenceCount = ctx.refs.size;
  const documentReferenceUris = [
    ref(ctx, 'index.txt', 'Word content index', 'index'),
    ref(ctx, 'issues.txt', 'Complete issue ledger', 'issues'),
    ref(ctx, 'coverage.json', 'Source coverage', 'coverage'),
  ];
  if (graph.objects.some(object => object.attributes.revision || excluded(object))) {
    documentReferenceUris.push(ref(ctx, 'review/reading.txt', 'Source revisions and hidden content', 'review'));
    alert(ctx, 'WORD_CURRENT_CONTENT_VIEW', graph.source?.origin==='original-binary'
      ? 'Field instructions are withheld. Outside admitted formula fields, original DOC text has not been filtered for hidden or deleted revisions.'
      : 'Reading uses current content: stored insertions are included; deleted content and field instructions remain in source/review resources.', 'info');
  }
  const readingReferenceCount = ctx.refs.size;
  for (const story of graph.stories) if (!['body', 'textbox'].includes(story.kind)
    && story.attributes?.excluded !== true && story.attributes?.excludedFromDefault !== true) {
    const route = `${story.route}/reading.txt`;
    if (!ctx.refs.has(ctx.options.uri(route))) ref(ctx, route, `${story.kind} story`, 'story');
  }
  return {ctx, body, sourceAlertCount, readingAlertCount, bodyReferenceCount, readingReferenceCount, documentReferenceUris};
}

export function projectWordReadingBatch(graph: WordGraph, options: WordProjectionOptions, plain: ReadonlyMap<number, readonly string[]>) {
  const {ctx, body, sourceAlertCount, readingAlertCount, bodyReferenceCount, readingReferenceCount, documentReferenceUris} =
    readingContext(graph, options, plain);
  const projected = textResource(body.lines, ctx, undefined, body.blocks, body.spans, undefined, Infinity);
  return {
    ...projected, coverage: coverage(ctx),
    sourceAlerts: projected.alerts.slice(0, sourceAlertCount),
    readingAlerts: projected.alerts.slice(sourceAlertCount, readingAlertCount),
    documentAlerts: projected.alerts.slice(readingAlertCount),
    bodyReferences: projected.references.slice(0, bodyReferenceCount),
    documentReferences: documentReferenceUris.map(uri => projected.references.find(reference => reference.uri === uri)!),
    storyReferences: projected.references.slice(readingReferenceCount),
  };
}

export function projectWordReading(graph: WordGraph, options: WordProjectionOptions, onMetadataQuality?: (knownLoss: boolean) => void): TextResource & { coverage: WordCoverage } {
  const {ctx, body} = readingContext(graph, options);
  const result = {...textResource(body.lines, ctx, graph, body.blocks, body.spans),
    coverage: coverage(ctx), processedUnits:graph.objects.length, totalUnits:graph.objects.length, sealed:true};
  onMetadataQuality?.(textKnownLoss(ctx));
  return result;
}

export function projectWord(graph: WordGraph, options: WordProjectionOptions): WordProjection {
  const {ctx, body} = readingContext(graph, options);
  const map = sourceMap(ctx, body, options.review ? 'review/reading.txt' : 'body/reading.txt'), covered = coverage(ctx);
  const resources: [string, PublishedResource][] = [...ctx.assets.entries()];
  const reading = textResource(body.lines, ctx, graph, body.blocks, body.spans);
  const portable = { ...ctx, portable: true };
  return { ...reading, blocks: body.blocks, references: reading.references, alerts: reading.alerts,
    resources, sourceMap: map, coverage: covered, materializeOwnerIds: [...ctx.requests], raw: graph,
    html: portableBlocks(rootIds(ctx), portable), markdown: rootIds(ctx).map(id => portableMarkdown(ctx.objects.get(id)!, portable)).filter(Boolean).join('\n\n'), processedUnits: graph.objects.length, totalUnits: graph.objects.length, sealed: true };
}

export function exportWordGraph(graph: WordGraph, scope?: string): WordGraph {
  let selected = graph.objects;
  let stories = graph.stories;
  const paragraphShells = new Set<string>(), fieldScopeParents = new Map<string,string>();
  const prunedXml = new Set<string>();
  const sourceOrder = new Map<string,number>();
  if (scope && !['', 'reading.txt', 'body/reading.txt', 'data.json', 'review/reading.txt'].includes(scope)) {
    const route = scope.replace(/\/[^/]+$/, '');
    const owner = graph.objects.find(object => object.route === route);
    const story = graph.stories.find(story => story.route === route);
    if (!owner && !story) throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', 'Word JSON export scope does not exist.', { reason: 'word-export-scope' });
    const ids = new Set<string>(), byId = new Map(graph.objects.map(object => [object.sourceId, object]));
    const byStory = new Map(graph.stories.map(item => [item.id, item])), referencedStories = new Set<string>();
    const walk = (id: string) => {
      if (ids.has(id)) return;
      const object = byId.get(id); if (!object) return;
      if (owner?.kind === 'field' && object !== owner && (!object.childIds.length || nontext.has(object.kind)) && !fieldContainsSource(owner,object)) return;
      ids.add(id);
      for (const child of object.childIds) { walk(child); if (!ids.has(child) || prunedXml.has(child)) prunedXml.add(id); }
      if (typeof object.attributes.storyRef === 'string') {
        const target = byStory.get(object.attributes.storyRef);
        if (target) { referencedStories.add(target.id); for (const root of target.rootIds) walk(root); }
      }
    };
    for (const id of owner ? [owner.sourceId] : story!.rootIds) walk(id);
    if (owner?.kind === 'field') {
      const pending = graph.stories.flatMap(item=>item.rootIds).reverse();
      while (pending.length) {
        const id = pending.pop()!;
        if (sourceOrder.has(id)) continue;
        sourceOrder.set(id,sourceOrder.size);
        const object = byId.get(id);
        if (object) for (let i=object.childIds.length-1;i>=0;i--) pending.push(object.childIds[i]!);
      }
      for (const id of Array.isArray(owner.attributes.continuationSourceIds) ? owner.attributes.continuationSourceIds : []) walk(String(id));
      for (const id of [...ids]) {
        const object = byId.get(id)!;
        if (object.parentId && ids.has(object.parentId)) continue;
        let ancestor = object.parentId ? byId.get(object.parentId) : undefined;
        const path = new Set<string>();
        while (ancestor && ancestor.kind !== 'paragraph') {
          if (path.has(ancestor.sourceId) || path.size >= 128) fail('Word field scope ancestry is cyclic or too deep.');
          path.add(ancestor.sourceId);
          ancestor = ancestor.parentId ? byId.get(ancestor.parentId) : undefined;
        }
        if (ancestor) { ids.add(ancestor.sourceId); paragraphShells.add(ancestor.sourceId); fieldScopeParents.set(id,ancestor.sourceId); }
      }
    }
    selected = graph.objects.filter(object => ids.has(object.sourceId));
    const selectedStories = new Set(selected.map(object => object.storyId));
    stories = graph.stories.filter(item => referencedStories.has(item.id) || selectedStories.has(item.id)).map(item => ({ ...item, rootIds: item.rootIds.filter(id => ids.has(id)) }));
  }
  const ids = new Set(selected.map(object => object.sourceId));
  const representations = graph.representations.filter(rep => ids.has(rep.ownerId ?? rep.sourceId ?? '') && isAdmittedWordRepresentation(rep) && rep.role !== 'candidate');
  const admitted = new Set(representations.map(rep => rep.id));
  const scoped = !!scope && !['', 'reading.txt', 'body/reading.txt', 'data.json', 'review/reading.txt'].includes(scope);
  const issues = graph.issues.filter(issue => scoped ? ids.has(issue.sourceId ?? issue.ownerId ?? '') : true);
  const issueIds = new Set(issues.map(issue=>issue.id));
  if (!scoped) {
    const objects = selected.map(object => {
      const representationIds = object.representationIds.filter(id => admitted.has(id));
      const filteredIssues = object.issueIds.filter(id => issueIds.has(id));
      return representationIds.length === object.representationIds.length && filteredIssues.length === object.issueIds.length
        ? object : {...object, representationIds, issueIds: filteredIssues};
    });
    return {...graph, objects, representations, issues,
      exportProjection: {kind:'ordinary-json',scope:scope??'document',candidateRepresentationsIncluded:false},
      coverage:projectWordCoverage(graph, {uri:route=>route})};
  }
  const base: WordGraph = scoped ? {schemaVersion:graph.schemaVersion,source:graph.source,stories:[],objects:[],representations:[],issues:[],inventory:{scope:'selected-objects',packageInventoryIncluded:false},coverage:{scope,unit:'source-object',count:selected.length}} : graph;
  const projectedParents = new Map(selected.map(object => [object.sourceId, fieldScopeParents.get(object.sourceId) ?? (object.parentId && ids.has(object.parentId) ? object.parentId : null)]));
  const projectedChildren = new Map(selected.map(object => [object.sourceId, object.childIds.filter(id => ids.has(id) && projectedParents.get(id) === object.sourceId)]));
  for (const object of selected) {
    const parent = projectedParents.get(object.sourceId);
    if (parent && fieldScopeParents.has(object.sourceId) && object.parentId !== parent) projectedChildren.get(parent)!.push(object.sourceId);
  }
  for (const id of paragraphShells) projectedChildren.get(id)!.sort((a,b)=>sourceOrder.get(a)!-sourceOrder.get(b)!);
  const result: WordGraph = { ...base, stories:stories.map(story=>scoped?{id:story.id,route:story.route,kind:story.kind,rootIds:story.rootIds}:story), objects: selected.map(object => {
    const value = { ...object, attributes:{...object.attributes}, parentId:projectedParents.get(object.sourceId)!, childIds:projectedChildren.get(object.sourceId) ?? [], representationIds: object.representationIds.filter(id => admitted.has(id)),issueIds:object.issueIds.filter(id=>issueIds.has(id)) };
    if (paragraphShells.has(object.sourceId)) {
      value.attributes = {sourceParagraphAttributes:{...object.attributes},sourceXmlCompleteness:'selected-descendants',projectionRole:'field-scope-paragraph',excludedFromDefault:object.attributes.excludedFromDefault === true};
    } else if (prunedXml.has(object.sourceId) && object.kind !== 'field') {
      value.attributes.sourceXmlCompleteness = 'selected-descendants';
      delete value.attributes.sourceXmlKind;
    }
    if (Array.isArray(value.attributes.continuationSourceIds)) {
      const included = value.attributes.continuationSourceIds.filter(id => ids.has(String(id)));
      if (included.length !== value.attributes.continuationSourceIds.length) value.attributes.continuationScope = 'partial';
      value.attributes.continuationSourceIds = included;
    }
    return value;
  }), representations,
    issues,
    exportProjection: { kind: 'ordinary-json', scope: scope ?? 'document', candidateRepresentationsIncluded: false } };
  const sourceById = new Map(selected.map(object => [object.sourceId, object]));
  if (scoped) for (const story of result.stories) {
    const roots = new Set(story.rootIds);
    for (const id of paragraphShells) if (sourceById.get(id)?.storyId === story.id && projectedParents.get(id) === null) roots.add(id);
    for (const object of result.objects) if (object.storyId === story.id && object.parentId === null) roots.add(object.sourceId);
    story.rootIds = [...roots];
    if (paragraphShells.size) story.rootIds.sort((a,b)=>sourceOrder.get(a)!-sourceOrder.get(b)!);
  }
  const evidence: WordGraph = { ...result, objects: result.objects.map(object => ({...object, representationIds: sourceById.get(object.sourceId)!.representationIds})),
    representations: graph.representations.filter(rep => ids.has(rep.ownerId ?? rep.sourceId ?? '')) };
  return { ...result, coverage: projectWordCoverage(evidence, {uri: route => route}) };
}

function scopeIds(route: string, ctx: Context): string[] | null {
  if (['', 'reading.txt', 'body/reading.txt', 'data.json', 'review/reading.txt'].includes(route)) return rootIds(ctx);
  const base = route.replace(/\/(?:reading\.txt|grid\.txt|table\.html|data\.json)$/, '');
  const story = ctx.graph.stories.find(item => item.route === base);
  if (story) return story.rootIds;
  const object = ctx.routes.get(base);
  if (object?.kind === 'field') ctx.fieldScope = object.sourceId;
  return object ? [object.sourceId] : null;
}
function decorationHtml(tag: NonNullable<Segment['decorationTag']>) {
  const element = tag.kind === 'underline' ? 'u' : tag.kind === 'strike' ? 's'
    : tag.kind === 'highlight' ? 'mark' : 'span';
  if (tag.closing) return `</${element}>`;
  const styles: string[] = tag.preserveWhitespace ? ['white-space:pre-wrap'] : [];
  if (tag.kind === 'highlight') {
    return `<mark data-highlight="${html(tag.style)}"${styles.length ? ` style="${styles.join(';')}"` : ''}>`;
  }
  if (tag.kind === 'emphasis') {
    const eastAsian = /^(ja|zh-(?:CN|SG|Hans))/i.test(tag.language ?? '');
    const circleComma = /^(ko|zh-(?:TW|HK|MO|Hant))/i.test(tag.language ?? '');
    const mark = new Map([['dot','filled dot'],['underDot','filled dot'],['circle','open circle'],['comma',circleComma ? 'open circle' : "'、'"]]).get(tag.style);
    if (mark) styles.push(`text-emphasis-style:${mark}`, `text-emphasis-position:${tag.style === 'underDot' || tag.style === 'dot' && eastAsian ? 'under' : 'over'} right`);
    return `<span data-emphasis="${html(tag.style)}"${tag.language ? ` lang="${html(tag.language)}"` : ''}${styles.length ? ` style="${html(styles.join(';'))}"` : ''}>`;
  }
  const style = tag.style === 'double' ? 'double' : /wave|wavy/i.test(tag.style) ? 'wavy' : /dot/i.test(tag.style) ? 'dotted' : /dash/i.test(tag.style) ? 'dashed' : 'solid';
  if (tag.style !== 'single') styles.push(`text-decoration-style:${style}`);
  return `<${element}${tag.style !== 'single' ? ` data-style="${html(tag.style)}"` : ''}${styles.length ? ` style="${styles.join(';')}"` : ''}>`;
}
function portableSegment(segment: Segment, rebuiltListOwner?: string) {
  return !segment.structural || segment.structural === 'list' && segment.ids.at(-1) !== rebuiltListOwner;
}

function htmlWithReferences(object: WordObject, ctx: Context) {
  const targets: (readonly string[])[] = [];
  const htmlReferences = (markup: string, uris: readonly string[]) => {
    if (!markup || !uris.length) return markup;
    const index = targets.push(uris) - 1;
    return `<@${index}>${markup}</@${index}>`;
  };
  const annotated = portableHtml(object, { ...ctx, htmlReferences, portable: true });
  const printed = new Map<string, LineRange[]>();
  const starts: number[] = [];
  let line = 1;
  let previousWasCr = false;
  const markup = annotated.replace(/<(\/?)@(\d+)>|\r|\n|[^<\r\n]+|</g, (text, end, index) => {
    if (index !== undefined) {
      const id = Number(index);
      if (end) {
        const range = lineRange(starts[id]!, line);
        for (const uri of targets[id]!) {
          const ranges = printed.get(uri);
          if (ranges) ranges.push(range);
          else printed.set(uri, [range]);
        }
      } else {
        starts[id] = line;
      }
      return '';
    }
    if (text === '\r' || text === '\n' && !previousWasCr) line++;
    previousWasCr = text === '\r';
    return text;
  });
  return { markup, printed };
}

function generatedHtml(input: Segment[], ctx: Context, rebuiltListOwner?: string): string {
  return scriptSegments(input).filter(segment => portableSegment(segment, rebuiltListOwner)).map(segment => {
    if (segment.tableBlock) return portableHtml(ctx.objects.get(segment.tableBlock.sourceId)!,ctx,new Set(segment.tableBlock.ancestors));
    if (segment.resourceLink) {
      const link = segment.resourceLink;
      const bind = ctx.htmlReferences;
      if (link.kind === 'preview') {
        const preview = `<img src="${html(link.uri)}" alt="${html(link.title)}">`;
        const data = `<a href="${html(link.data)}">Source details</a>`;
        const recovery = link.recovery ? `<a href="${html(link.recovery)}">Unresolved content</a>` : '';
        return (bind?.(preview, [link.uri]) ?? preview) + (bind?.(data, [link.data]) ?? data)
          + (link.recovery ? bind?.(recovery, [link.recovery]) ?? recovery : '');
      }
      const title = link.kind === 'story' ? '' : ` title="${html(link.title)}"`;
      const markup = `<a href="${html(link.uri)}"${title}>${html(segment.text)}</a>`;
      return bind?.(markup, resourceLinkUris(link)) ?? markup;
    }
    if (segment.decorationTag) return decorationHtml(segment.decorationTag);
    if (segment.scriptGroup) return `<${segment.scriptGroup === 'super' ? 'sup' : 'sub'}>${segment.scriptParts ? generatedHtml(segment.scriptParts, ctx) : html(segment.text.slice(2, -1))}</${segment.scriptGroup === 'super' ? 'sup' : 'sub'}>`;
    if (!segment.generated) return html(segment.text).replace(/\n/g, '<br>');
    let text = html(segment.text);
    for (const reference of ctx.refs.values()) if (reference.status === 'available') {
      const escaped = html(reference.uri);
      if (!text.includes(escaped)) continue;
      const markup = `<a href="${escaped}">${escaped}</a>`;
      text = text.split(escaped).join(ctx.htmlReferences?.(markup, [reference.uri]) ?? markup);
    }
    return text.replace(/\n/g, '<br>');
  }).join('');
}
function portableHtml(object: WordObject, ctx: Context, stack = new Set<string>()): string {
  if (stack.has(object.sourceId) || stack.size >= 128) fail('Word HTML source traversal is cyclic or too deep.');
  const next = new Set(stack).add(object.sourceId);
  if (object.sourceId === ctx.fieldScope) return scopedFieldParts(object,ctx,stack).map(parts => `<p>${generatedHtml(parts,ctx)}</p>`).join('');
  if (excluded(object) && !ctx.options.review) return generatedHtml(segments(object, ctx, stack), ctx);
  if (object.kind === 'paragraph') {
    const parts=segments(object,ctx,stack), { heading } = paragraphSemantics(object), tag=heading && hasHeading(parts, object)?`h${heading}`:'p';
    let result='', inline:Segment[]=[];
    const flush=()=>{const content=generatedHtml(inline,ctx);if(content.trim())result+=`<${tag}>${content}</${tag}>`;inline=[];};
    for(const part of parts) {
      if(part.tableBlock){flush();result+=generatedHtml([part],ctx);}else inline.push(part);
    }
    flush();return result;
  }
  if (object.kind === 'table') {
    const cells = tableCells(object, ctx);
    const extra = (item: WordObject): boolean => item.childIds.some(id => { const child = ctx.objects.get(id)!; return child.kind === 'row' ? extra(child) : child.kind !== 'cell'; });
    const ambiguousMerge = cells.some(cell => ['continue', 'continuation', 'vMerge-continue'].includes(String(cell.attributes.merge)) && segments(cell, ctx, next).some(part => part.tableBlock || part.text.length > 0));
    if (extra(object) || ambiguousMerge) {
      const flow = newFlow();
      const bind = ctx.htmlReferences;
      if (bind) flow.referenceLines = new Map();
      emitObject(object, ctx, flow);
      const ids = new Set(flow.spans.map(span => span.sourceId));
      const resources = [...ctx.resourceMarkers.values()].filter(segment => segment.ids.some(id => ids.has(id)));
      const lines = bind ? flow.lines.map((line, index) => bind(html(line), flow.referenceLines!.get(index + 1) ?? [])).join('\n')
        : html(flow.lines.join('\n'));
      return `<pre>${lines}</pre>` + (resources.length
        ? `<aside>${resources.map(segment => generatedHtml([segment], ctx)).join('<br>')}</aside>` : '');
    }
    const rows = new Map<unknown, string[]>();
    for (const cell of cells) {
      const attr = cell.attributes;
      if (!rows.has(attr.row)) rows.set(attr.row, []);
      if (attr.merge === 'continue' || attr.merge === 'continuation' || attr.merge === 'vMerge-continue') continue;
      const content = portableBlocks(cell.childIds, ctx, next);
      rows.get(attr.row)!.push(`<td rowspan="${Number(attr.rowSpan ?? 1)}" colspan="${Number(attr.columnSpan ?? attr.colSpan ?? 1)}">${content}</td>`);
    }
    return `<table>${[...rows.values()].map(cells => `<tr>${cells.join('')}</tr>`).join('')}</table>`;
  }
  if (object.childIds.length && !nontext.has(object.kind) && !reading(object, ctx)) return portableBlocks(object.childIds, ctx, next);
  return generatedHtml(segments(object, ctx, stack), ctx);
}
function portableBlocks(ids: string[], ctx: Context, stack = new Set<string>()): string {
  let result = '', list: { key: string; tag: string } | undefined;
  const close = () => { if (list) { result += `</${list.tag}>`; list = undefined; } };
  for (const id of ids) {
    const object = ctx.objects.get(id)!, semantics = paragraphSemantics(object);
    if (object.kind === 'paragraph' && semantics.numbering && !semantics.heading && (!excluded(object) || ctx.options.review)) {
      const num = semantics.numbering, tag = num.numFmt === 'bullet' ? 'ul' : 'ol';
      const key = `${num.numId ?? ''}:${semantics.level}:${tag}`;
      if (list?.key !== key) {
        close(); list = { key, tag };
        const counters = record(num.numberingState) ? num.numberingState : {};
        const start = Number(counters[String(semantics.level)]);
        result += `<${tag}${tag === 'ol' && integer(start) ? ` start="${start}"` : ''} data-level="${semantics.level}">`;
      }
      const marker = typeof object.attributes.resolvedMarker === 'string' ? object.attributes.resolvedMarker : '';
      const unresolved = num.status === 'unresolved';
      result += `<li data-source-marker="${html(unresolved ? '' : marker)}"${marker || unresolved || num.status === 'resolved' ? ' style="list-style-type:none"' : ''}>${marker && !unresolved ? `<span class="source-list-marker">${html(marker)}</span> ` : ''}${generatedHtml(segments(object, ctx, stack), ctx, object.sourceId)}</li>`;
    } else { close(); result += portableHtml(object, ctx, stack); }
  }
  close(); return result;
}
const markdownText = (text: string) => text.replace(/([\\`*\[\]<>|])/g, '\\$1');
function generatedMarkdown(input: Segment[], ctx: Context, rebuiltListOwner?: string): string {
  return scriptSegments(input).filter(segment => portableSegment(segment, rebuiltListOwner)).map(segment => {
    if(segment.tableBlock)return `\n\n${portableMarkdown(ctx.objects.get(segment.tableBlock.sourceId)!,ctx,new Set(segment.tableBlock.ancestors))}\n\n`;
    if (segment.resourceLink) {
      const link = segment.resourceLink;
      if (link.kind === 'story') return `[${markdownText(segment.text)}](${link.uri})`;
      return link.kind === 'preview' ? `![${markdownText(link.title)}](${link.uri}) [Source details](${link.data})`
          + (link.recovery ? ` [Unresolved content](${link.recovery})` : '')
        : `[${markdownText(segment.text)}](${link.uri})`;
    }
    if (segment.decorationTag) return decorationHtml(segment.decorationTag);
    if (segment.scriptGroup) return segment.scriptParts ? `${segment.scriptGroup === 'super' ? '^' : '_'}{${generatedMarkdown(segment.scriptParts, ctx)}}` : segment.text;
    if (segment.math) return segment.text;
    if (segment.structural === 'list') return segment.text.replace(/[\x21-\x2f\x3a-\x40\x5b-\x60\x7b-\x7e]/g, '\\$&');
    if (!segment.generated) return markdownText(segment.text);
    let value = markdownText(segment.text);
    for (const reference of ctx.refs.values()) if (reference.status === 'available') value = value.split(markdownText(reference.uri)).join(`[${markdownText(reference.label ?? 'Source')}](${reference.uri})`);
    return value;
  }).join('');
}
function portableMarkdown(object: WordObject, ctx: Context, stack = new Set<string>()): string {
  if (stack.has(object.sourceId) || stack.size >= 128) fail('Word Markdown source traversal is cyclic or too deep.');
  const next = new Set(stack).add(object.sourceId);
  if (object.sourceId === ctx.fieldScope) return scopedFieldParts(object,ctx,stack).map(parts => generatedMarkdown(parts,ctx)).join('\n\n');
  if (excluded(object) && !ctx.options.review) return generatedMarkdown(segments(object, ctx, stack), ctx);
  if (object.kind === 'paragraph') {
    const parts = segments(object, ctx, stack), { heading: sourceHeading, numbering, level } = paragraphSemantics(object);
    const heading = hasHeading(parts, object) ? sourceHeading : undefined;
    const value = generatedMarkdown(parts, ctx, !heading && numbering ? object.sourceId : undefined);
    const marker = numbering?.status !== 'unresolved' && typeof object.attributes.resolvedMarker === 'string' ? object.attributes.resolvedMarker : '';
    if (!value.trim() && !marker) return '';
    if (heading) {
      if(!parts.some(part=>part.tableBlock)) return `${'#'.repeat(heading)} ${value.replace(/^\s*\n/, '')}`;
      const blocks:string[]=[], inline:Segment[]=[];
      const flush=()=>{
        const content=generatedMarkdown(inline,ctx).trim();
        if(content)blocks.push(`${'#'.repeat(heading)} ${content.replace(/\n/g,'<br>')}`);
        inline.length=0;
      };
      for(const part of parts) {
        if(part.tableBlock){flush();blocks.push(generatedMarkdown([part],ctx).trim());}else inline.push(part);
      }
      flush();return blocks.join('\n\n');
    }
    if (numbering) {
      if (numbering.status === 'resolved' && !marker) return value;
      const sourceMarker = numbering.numFmt === 'bullet' ? '' : marker && !/^\d+[.)]$/.test(marker) ? `${markdownText(marker)} ` : '';
      const prefix=`${'  '.repeat(level)}${numbering.numFmt === 'bullet' ? '-' : /^\d+[.)]$/.test(marker) ? `${parseInt(marker)}.` : '1.'} `;
      const body=value.replace(/\n(?=.)/g,`\n${' '.repeat(prefix.length)}`);
      return `${prefix}${sourceMarker}${body}`;
    }
    return value;
  }
  if (object.kind === 'table') {
    const cells = tableCells(object, ctx), offset = object.attributes.coordinateBase === 0 ? 1 : 0;
    let cols = 0;
    for (const cell of cells) cols = Math.max(cols, Number(cell.attributes.column ?? cell.attributes.col) + offset);
    const unsupported = (item: WordObject): boolean => item.childIds.some(id => { const child = ctx.objects.get(id)!; return child.kind === 'row' ? unsupported(child) : child.kind !== 'cell'; });
    if (unsupported(object) || !integer(cols) || cols > 256 || cells.some(cell => Number(cell.attributes.rowSpan ?? 1) > 1 || Number(cell.attributes.columnSpan ?? cell.attributes.colSpan ?? 1) > 1 || cell.attributes.merge || segments(cell,ctx,next).some(part=>part.tableBlock))) return portableHtml(object, ctx, stack);
    const rows = new Map<number, Map<number, string>>();
    for (const cell of cells) {
      const row = Number(cell.attributes.row) + offset, col = Number(cell.attributes.column ?? cell.attributes.col) + offset;
      if (!integer(row) || !integer(col)) return portableHtml(object, ctx, stack);
      if (!rows.has(row)) rows.set(row, new Map());
      rows.get(row)!.set(col, generatedMarkdown(segments(cell, ctx, next), ctx).replace(/\n/g, '<br>'));
    }
    const lines: string[] = [];
    for (const values of rows.values()) {
      lines.push(markdownTableRow(Array.from({ length: cols }, (_, index) => markdownTableCell(values.get(index + 1) ?? '', true))));
      if (lines.length === 1) lines.push(markdownTableSeparator(cols));
    }
    return lines.join('\n');
  }
  if (object.childIds.length && !nontext.has(object.kind) && !reading(object, ctx)) return object.childIds.map(id => portableMarkdown(ctx.objects.get(id)!, ctx, next)).filter(Boolean).join('\n\n');
  return generatedMarkdown(segments(object, ctx, stack), ctx);
}
export function exportWordPortable(graph: WordGraph, route: string, options: WordProjectionOptions, format: 'all' | 'text' | 'html' | 'markdown' = 'all'): WordPortableProjection | null {
  const fullOptions = { ...options, maxTableRowBytes: Number.MAX_SAFE_INTEGER, review: route === 'review/reading.txt' || options.review,
    grid: { ...options.grid, maxCellCharacters: Number.MAX_SAFE_INTEGER } };
  const ctx = context(graph, fullOptions), ids = scopeIds(route, ctx);
  if (!ids) return null;
  ctx.portable = true;
  sourceAlerts(ctx);
  const flow = flowFor(ids, ctx);
  const wantHtml = format === 'all' || format === 'html', wantMarkdown = format === 'all' || format === 'markdown';
  let markup = wantHtml ? portableBlocks(ids, ctx) : '';
  let markdown = wantMarkdown ? ids.map(id => portableMarkdown(ctx.objects.get(id)!, ctx)).filter(Boolean).join('\n\n') + '\n' : '';
  const markers = [...ctx.resourceMarkers.values()];
  const note = (segment: Segment) => { const link = segment.resourceLink!; return link.kind === 'unresolved' ? link.title : link.kind === 'preview' ? link.diagnostic : undefined; };
  const notes = markers.filter(segment => note(segment));
  const text = flow.lines.join('\n') + (markers.length ? '\n\nResources:\n' + markers.map(segment =>
    {const link=segment.resourceLink!; return `${segment.text}: ${link.uri}${link.kind !== 'story' ? `; details: ${link.data}${link.recovery ? `; recovery: ${link.recovery}` : ''}` : ''}${note(segment) ? ` — ${note(segment)}` : ''}`;}).join('\n') : '');
  if (notes.length) {
    if (wantMarkdown) markdown += '\nObject notes:\n' + notes.map(segment => `- ${markdownText(segment.text)}: ${markdownText(note(segment)!)}`).join('\n') + '\n';
    if (wantHtml) markup += '<aside><h2>Object notes</h2><ul>' + notes.map(segment => `<li>${html(segment.text)}: ${html(note(segment)!)}</li>`).join('') + '</ul></aside>';
  }
  if (Buffer.byteLength(text) > ctx.maxBytes) fail('Word text export exceeds its byte budget.', true);
  if (Buffer.byteLength(markup) > ctx.maxBytes) fail('Word HTML export exceeds its byte budget.', true);
  if (Buffer.byteLength(markdown) > ctx.maxBytes) fail('Word Markdown export exceeds its byte budget.', true);
  const raw=exportWordGraph(graph,route), idsInScope=new Set(raw.objects.map(o=>o.sourceId)), map=sourceMap(ctx,flow,route);
  map.sources=map.sources.filter(source=>idsInScope.has(source.sourceId));
  return { text, html: wantHtml ? `<!doctype html>\n<html><head><meta charset="utf-8"><title>Word document</title></head><body>\n${markup}\n</body></html>\n` : '', markdown,
    raw, references: storedReferences(ctx, referenceRanges(ctx, flow.spans)), alerts: storedAlerts(ctx, flow.spans), sourceMap: map };
}
