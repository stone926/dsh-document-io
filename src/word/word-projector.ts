import { wordEmbeddedEntries } from './word-embedded-info.js';
import { formulaGaps } from '../office/office-math-gaps.js';
import { diagramLines } from './word-source-diagram.js';
import { wordObjectCoverage } from '../office/object-coverage.js';
import { stripInlineMarkup } from '../view/search-projection.js';
import { displayRoute } from '../resource-uri.js';
import { drawingContent, reviewObject, wordFormValue, wordHiddenKind, wordHiddenSummary } from './word-projection-core.js';
import { wordSourceOwner, wordEvidencePath, wordObjectPath, wordStoryPath } from '../word/word-routes.js';
import { wordMediaResource } from '../media-resources.js';
import { chartGrid } from '../office/office-chart-grid.js';
import { documentField } from '../document-fields.js';
import { commentHeader, externalReadingStory, storyAddress, textboxChainSuffix } from './word-story-reading.js';
import { hasUserBookmarks } from './word-bookmarks.js';
import { headerOrFooter } from './word-page-fields.js';
import { wordFields, wordLinks } from '../office/office-field-readings.js';
import { unitTitle } from '../view/outline.js';
import { issueLedgerFooter, WORD_ISSUE_SOURCE, wordIssueCounts } from '../resource-issues.js';
import { diagnosticText, diagnosticWriter } from '../diagnostic-text.js';
import { escapeHtml } from '../resource-projection-utils.js';
import { DocumentError } from '../errors.js';
import { describeFontPuaConflict } from '../font/font-pua-diagnostics.js';
import { isFontPuaConflict } from '../font/font-pua-policy.js';
import { jsonLines } from '../resource-payloads.js';
import { JsonArray } from '../virtual-json-lines.js';
import { escapeLine, jsonLine } from '../line-escape.js';
import type { LineBlock } from '../grid-types.js';
import { emptyReadingImpact } from '../reading-semantics.js';
import { lineRange, mergeRanges } from '../reading-facts.js';
import { IMAGE_RESOURCE_LEAF } from '../resource-uri.js';
import type { AlertImpact, AlertParams, LineRange, PublishedResource, ResourceAlert, ResourceReference, TextResource } from '../resource-types.js';
import { singleWordPayload } from './word-payload.js';
import { wordObjectForKey, wordObjectImageRoute } from './word-image-routes.js';
import { hasSourceXml } from './word-source-xml.js';
import type { WordEvidenceRoute, WordGraph, WordIssue, WordMetadataHead, WordObject, WordProjectionOptions, WordProjection, WordSourceMap, WordSourceSpan, WordPortableProjection } from './word-types.js';
import {
  alert, buildContext, content, conversionReasons, DEFAULT_MAX_BYTES, escapeWordText, excluded, fail,
  fieldContainsSource, isAdmittedWordRepresentation, isFormulaIssue, newFlow, nontext, paragraphSemantics, previewAsset,
  reading, record, ref, reps, rootIds, scopeIds, singlePlainWordLine, visualOnly, WORD_ALERT_LINE_RANGE_CAP,
  WORD_VIEW_MAX_LINES, wordParagraphSemantics, wordRunDecorations, wordRunScript,
  type Context, type Flow, type UriResolver, type WordProjectedDocument,
} from './word-projection-core.js';
import { relationLines } from '../office/shape-reading.js';
import { floatingAnchor, wordRelations, projectWordBlocks, projectWordDocument, projectWordTable, visibleSourceIds, wordTableEvidence } from './word-projection-model.js';
import { formatWordResourcesAppendix, renderWordBlocksToFlow, renderWordFlow, renderWordTableFlow } from './word-render-text.js';
import { htmlWithReferences, renderWordHtml, renderWordHtmlBlocks, renderWordMarkdown, renderWordMarkdownBlocks } from './word-render-portable.js';

export type { WordGraph, WordObject, WordRepresentation, WordProjectionOptions, WordProjection } from './word-types.js';
export {
  escapeWordText, isAdmittedWordRepresentation, singlePlainWordLine,
  WORD_ALERT_LINE_RANGE_CAP, WORD_VIEW_MAX_LINES,
  wordParagraphSemantics, wordRunDecorations, wordRunScript,
};

function sourceMapSource(object: WordObject): WordSourceMap['sources'][number] {
  const { heading, numbering, level } = paragraphSemantics(object), style = record(object.attributes.style) ? object.attributes.style : object.attributes;
  return {
    sourceId: object.sourceId, route: object.route, locator: object.locator, disposition: String(object.attributes.disposition ?? 'structural'),
    ...(object.kind === 'paragraph' ? { semantics: { ...(typeof style.styleId === 'string' ? { styleId: style.styleId } : {}), ...(heading ? { headingLevel: heading } : {}), ...(numbering ? { listLevel: level, numbering } : {}) } } : {}),
  };
}

function sourceMapValue<Spans, Sources, Generated = WordSourceMap['generated']>(projection: string, spans: Spans, sources: Sources, generated: Generated) {
  return { projection, characterUnit: 'unicode-scalar', spans, sources, generated } as const;
}

function sourceMap(ctx: Context, flow: Flow, projection: string): WordSourceMap {
  return sourceMapValue(projection, flow.spans, ctx.graph.objects.map(sourceMapSource), flow.generated);
}

function formatWordSourceMapSpan(span: WordSourceSpan): Record<string, unknown> {
  return {
    lines: [span.startLine, span.endLine],
    startLine: span.startLine,
    endLine: span.endLine,
    route: span.route,
    sourceId: span.sourceId,
    ...(span.locator?.nodePath !== undefined ? { nodePath: span.locator.nodePath } : {}),
    locator: span.locator,
    precision: span.precision,
    ...(span.startChar !== undefined ? { startChar: span.startChar, endChar: span.endChar } : {}),
  };
}

function* compactWordSourceMapLines(map: {
  projection: string;
  characterUnit: string;
  spans: readonly Record<string, unknown>[];
  sources: readonly unknown[];
  generated: readonly unknown[];
}): Generator<string> {
  const esc = (line: string) => escapeLine(line, { keepTab: true, embedded: true });
  yield esc('{');
  yield esc(`  "projection": ${JSON.stringify(map.projection)},`);
  yield esc(`  "characterUnit": ${JSON.stringify(map.characterUnit)},`);
  const emitArray = function* (key: string, items: readonly unknown[], trailingComma: boolean) {
    const endSuffix = trailingComma ? ',' : '';
    if (!items.length) {
      yield esc(`  ${JSON.stringify(key)}: []${endSuffix}`);
      return;
    }
    yield esc(`  ${JSON.stringify(key)}: [`);
    for (let i = 0; i < items.length; i++) {
      yield esc(`    ${JSON.stringify(items[i])}${i + 1 < items.length ? ',' : ''}`);
    }
    yield esc(`  ]${endSuffix}`);
  };
  yield* emitArray('spans', map.spans, true);
  yield* emitArray('sources', map.sources, true);
  yield* emitArray('generated', map.generated, false);
  yield esc('}');
}

function* readingSpans(ctx: Context, flow: Flow) {
  for (const id of rootIds(ctx)) {
    const blocks = projectWordBlocks([id], ctx);
    renderWordBlocksToFlow(blocks, ctx, flow);
    yield* flow.spans.sort((a, b) => a.startLine - b.startLine || a.endLine - b.endLine);
    flow.spans.length = 0;
  }
}

function* sourceMapSpans(ctx: Context, flow: Flow) {
  for (const span of readingSpans(ctx, flow)) yield formatWordSourceMapSpan(span);
}

function bookmarkLines(ctx: Context, body: Flow | undefined, ids: Set<string>) {
  const locations = new Map<string, number>();
  if (!ids.size) return locations;
  for (const span of body?.spans ?? readingSpans(ctx, newFlow(true))) {
    if (!ids.has(span.sourceId)) continue;
    const first = locations.get(span.sourceId);
    if (!first || first > span.startLine) locations.set(span.sourceId, span.startLine);
  }
  return locations;
}

function* sourceMapSources(graph: WordGraph) {
  for (const object of graph.objects) yield sourceMapSource(object);
}

function referenceRanges(ctx: Context, spans: WordSourceSpan[]) {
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
    const base = wordSourceOwner(route), owner = ctx.routes.get(base), story = stories.get(base);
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

function storedReferences(ctx: Context, ranges: Map<string, LineRange[]>, uri?: UriResolver): ResourceReference[] {
  return [...ctx.refs.values()].map(reference => {
    const lines = mergeRanges(ranges.get(reference.uri ?? reference.label) ?? []);
    const route = reference.status === 'available' ? ctx.refRoutes.get(reference.uri) : undefined;
    const mapped = reference.status === 'available' && route && uri ? { ...reference, uri: uri(route) } : reference;
    return lines.length ? { ...mapped, inline: true, lines } : { ...mapped, inline: false };
  });
}

function textResource(lines: string[], ctx: Context, raw?: unknown, blocks?: LineBlock[], spans?: WordSourceSpan[],
  printed?: Map<string, LineRange[]>, alertRangeCap?: number,
  tableContexts?: import('../grid-types.js').TableContinuationContext[],
  tableRows?: import('../grid-types.js').WorksheetRowRun[]): TextResource {
  const known = spans ? spans.some(span => sourceKnownLoss(ctx, span.sourceId)) : textKnownLoss(ctx);
  const ranges = spans ? referenceRanges(ctx, spans) : printed ?? new Map<string, LineRange[]>();
  return {
    type: 'text', lines, references: storedReferences(ctx, ranges), alerts: storedAlerts(ctx, spans, alertRangeCap),
    semanticQuality: known ? 'known-loss' : 'not-verified', ...(blocks ? { blocks } : {}),
    ...(tableContexts?.length ? { tableContexts } : {}),
    ...(tableRows?.length ? { tableRows } : {}),
    ...(raw !== undefined ? { raw } : {}),
    sealed: true, representation: 'word-projection',
  };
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
  const ctx = buildContext(graph, route === 'meta/source-map.json'
    ? { ...options, maxLines: Number.MAX_SAFE_INTEGER, maxOutputBytes: Number.MAX_SAFE_INTEGER } : options);
  const flow = newFlow(true);
  const raw = route === 'meta/ir.json' ? graph : sourceMapValue('reading.txt',
    new JsonArray(sourceMapSpans(ctx, flow), true), new JsonArray(sourceMapSources(graph), true), new JsonArray(flow.generated, true));
  return { value: raw, summary: () => textResource([], ctx) };
}

function jsonResource(raw: unknown, ctx: Context): TextResource {
  return textResource(boundedJsonLines(raw, ctx.maxLines, ctx.maxBytes, false), ctx, raw);
}

export function projectWordMetadata(head: WordMetadataHead, options: WordProjectionOptions, knownLoss: boolean): TextResource {
  const raw = {
    source: head.source, stories: head.stories.map(({ rootIds: roots, ...story }) => ({ ...story, rootCount: roots.length })),
    normalization: head.normalization,
  };
  return {
    type: 'text', lines: boundedJsonLines(raw, options.maxLines ?? WORD_VIEW_MAX_LINES, options.maxOutputBytes ?? DEFAULT_MAX_BYTES, true),
    raw, references: [], alerts: [], semanticQuality: knownLoss ? 'known-loss' : 'not-verified', sealed: true, representation: 'word-projection',
  };
}

function sourceKnownLoss(ctx: Context, id: string) {
  const index = ctx.lossEvidence;
  if (index.sources.has(id)) return true;
  if (index.complete || index.checked.has(id)) return false;
  index.checked.add(id);
  const object = ctx.objects.get(id);
  if (object && object.attributes.disposition !== undefined && ['blocking', 'degraded'].includes(readingImpact(object, ctx))) {
    index.sources.add(id); return true;
  }
  return false;
}

function completeKnownLoss(ctx: Context) {
  const index = ctx.lossEvidence;
  if (!index.complete) {
    for (const id of ctx.objects.keys()) sourceKnownLoss(ctx, id);
    index.complete = true;
    index.checked.clear();
  }
  return index;
}

function textKnownLoss(ctx: Context) {
  const index = completeKnownLoss(ctx);
  if (index.textKnown === undefined) {
    index.textKnown = false;
    for (const id of index.sources) if (ctx.objects.has(id)) { index.textKnown = true; break; }
  }
  return index.textKnown;
}

export function wordMetadataKnownLoss(graph: WordGraph, options: WordProjectionOptions): boolean {
  return textKnownLoss(buildContext(graph, options));
}

function knownLossEvidence(ctx: Context, ids?: Set<string>) {
  if (ids) {
    const evidence = new Set<string>();
    for (const id of ids) if (sourceKnownLoss(ctx, id)) evidence.add(`source:${id}`);
    return evidence;
  }
  const index = completeKnownLoss(ctx);
  return index.all ??= new Set([...index.sources].map(id => `source:${id}`).concat([...index.unowned]));
}

function textReadingBoundary(ctx: Context) {
  const bodyIds = visibleSourceIds(rootIds(ctx), ctx);
  const externalIds = new Set<string>(), commentIds = new Set<string>();
  const nested = new Set<string>();
  const visual = ctx.graph.objects.filter(object => bodyIds.has(object.sourceId) && visualOnly(object, ctx));
  const drawingsNotExtracted = ctx.graph.objects.filter(object => bodyIds.has(object.sourceId) && !object.attributes.canvas
    && (ctx.issuesByOwner.get(object.sourceId) ?? []).some(issue => issue.code === 'DRAWING_CONTENT_UNSUPPORTED')).length;
  const characters = (ids: Set<string>) => [...ids].reduce((count, id) => {
    const object = ctx.objects.get(id)!, rep = reading(object, ctx);
    if (object.attributes.generatedDiagnostic === true || object.attributes.drawingKind === 'primitive') return count;
    return count + Array.from(rep ? content(rep) ?? '' : '').length;
  }, 0);
  const stories = ctx.graph.stories.filter(story => story.kind !== 'body' && story.attributes?.excluded !== true && story.attributes?.excludedFromDefault !== true).map(story => {
    const ids = visibleSourceIds(story.rootIds, ctx);
    const outside = new Set([...ids].filter(id => !bodyIds.has(id)));
    const refs = story.kind === 'comment' ? commentIds : externalIds;
    for (const id of outside) {
      refs.add(id);
      if (story.kind === 'header' || story.kind === 'footer') {
        const anchor = ctx.objects.get(id)!;
        const child = typeof anchor.attributes.storyRef === 'string' && ctx.stories.get(anchor.attributes.storyRef);
        if (child && child.attributes?.anchorId === id && !textboxChainSuffix(child) && headerOrFooter(child, ctx) === story) {
          nested.add(child.id);
        }
      }
    }
    return {
      id: story.id, kind: story.kind, route: `${displayRoute(wordStoryPath(story.route) + 'reading.txt')}`,
      admittedReadingCharacterCount: characters(ids), outsideBodyReadingCharacterCount: characters(outside),
      includedInBody: outside.size === 0, includedInParentStory: false,
      outsideBodyResponsibilityCount: [...outside].filter(id => {
        const disposition = ctx.objects.get(id)!.attributes.disposition;
        return disposition !== undefined && disposition !== 'metadata';
      }).length,
    };
  });
  // Nested stories may share the same characters. Count them once in
  // both the index disclosure and the full coverage record.
  for (const story of stories) if (nested.has(story.id)) story.includedInParentStory = true;
  const indexStoryCharacterCount = characters(externalIds);
  for (const id of commentIds) externalIds.add(id);
  return {
    scope: 'document-body', characterUnit: 'unicode-scalar', characterBasis: 'admitted source reading text; excludes generated markers and structural separators',
    drawingsNotExtracted, visualOnlyObjectCount: visual.length,
    visualOnlyByKind: Object.fromEntries(['picture', 'object', 'ole'].map(kind => [kind, visual.filter(object => object.kind === kind).length])),
    savedPreviewAvailableCount: visual.filter(object => previewAsset(object, ctx)).length, visualPixelsIncluded: false,
    imageContentSemantics: 'not-inferred', externalStoryCount: stories.filter(story => story.outsideBodyReadingCharacterCount > 0 || story.outsideBodyResponsibilityCount > 0).length,
    externalStoryCharacterCount: commentIds.size ? characters(externalIds) : indexStoryCharacterCount, indexStoryCharacterCount, stories,
  };
}

function coverage(ctx: Context) {
  const responsibilities = ctx.graph.objects.filter(object => object.attributes.disposition !== undefined);
  const counts: Record<string, number> = {};
  for (const object of responsibilities) {
    const rep = reading(object, ctx);
    const partial = (object.attributes.canvas || object.attributes.vectorLayout) && object.attributes.disposition !== 'represented';
    const key = excluded(object) ? 'excluded' : partial ? 'partial' : rep?.sourceCoverage === 'partial' ? 'unresolved' : rep ? 'represented' : String(object.attributes.disposition ?? 'unresolved');
    counts[key] = (counts[key] ?? 0) + 1;
  }
  const impacts = emptyReadingImpact();
  for (const object of responsibilities) impacts[readingImpact(object, ctx)]++;
  const knownLossCount = knownLossEvidence(ctx).size;
  return {
    ...ctx.graph.coverage, nonText: wordObjectCoverage(ctx.graph), sourceObjectCount: ctx.graph.objects.length, storyCount: ctx.graph.stories.length,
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
    mappingPrecision: 'unicode-scalar-inline; block-table-grid', visualPixelsIncluded: false,
  };
}

function readingImpact(object: WordObject, ctx: Context): 'blocking' | 'degraded' | 'deferred-visual' | 'none' {
  if (excluded(object) || object.attributes.disposition === 'metadata') return 'none';
  const rep = reading(object, ctx);
  if (rep) return rep.sourceCoverage === 'partial' ? 'degraded' : 'none';
  if (object.attributes.canvas || object.attributes.vectorLayout) return object.attributes.disposition === 'represented' ? 'none' : 'degraded';
  if (visualOnly(object, ctx)) {
    if (!previewAsset(object, ctx)) return 'blocking';
    const mathDeclared = Array.isArray(object.attributes.objects) && object.attributes.objects.some(entry => record(entry)
      && typeof entry.progId === 'string' && /equation|mathtype/i.test(entry.progId));
    const mathCode = (code: string, declared = mathDeclared) => isFormulaIssue(code)
      && (!['MTEF_STREAM_MISSING', 'MTEF_SOURCE_UNAVAILABLE'].includes(code) || declared);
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
  if (rep && content(rep)?.trim()) routes.push({ route: /\/equations\/\d+$/u.test(object.route) ? wordObjectPath(object.route) + '/latex.txt' : wordEvidencePath(object.route), kind: 'representation', containsPayload: 'verified', mapping: 'source-object' });
  if (object.kind === 'paragraph' && paragraphSemantics(object).numbering?.status === 'unresolved') routes.push({ route: wordEvidencePath(object.route), kind: 'numbering-context', containsPayload: 'verified', mapping: 'source-object' });
  if (typeof instruction === 'string' && instruction.trim()) routes.push({ route: wordEvidencePath(object.route), kind: 'field-instruction', containsPayload: 'verified', mapping: 'source-object' });
  if (Array.isArray(object.attributes.embeddedSources) && object.attributes.embeddedSources.length) {
    const available = object.attributes.embeddedSources.some(item => record(item) && (item.encoding === 'base64' && typeof item.data === 'string' && item.data.length > 0
      || item.encoding === 'package-part' && typeof item.part === 'string'));
    routes.push({ route: wordEvidencePath(object.route), kind: 'embedded-source', containsPayload: available ? 'verified' : 'unverified', mapping: 'source-object' });
  }
  const preview = previewAsset(object, ctx);
  if (preview?.type === 'image') {
    const originalField = preview.wordPreview?.field !== undefined;
    routes.push({ route: wordObjectImageRoute(object), kind: 'saved-preview',
      containsPayload: originalField ? 'verified' : 'unverified', mapping: originalField ? 'original-doc-field' : 'saved-source-preview' });
  } else if (object.kind === 'drawing' && Boolean(object.attributes.drawingLocator) && (hasSourceXml(object) || object.attributes.binaryDiagram)
    && (object.attributes.drawingKind === 'chart' || object.attributes.drawingKind === 'diagram'
      || object.attributes.drawingKind === 'primitive' || object.attributes.drawingKind === 'wordart'
      || drawingContent(object, ctx))) {
    routes.push({ route: wordObjectImageRoute(object), kind: 'isolated-drawing-render',
      containsPayload: 'verified', mapping: 'source-object' });
  }
  routes.push({ route: 'layout/index.txt', kind: 'document-layout', containsPayload: 'unverified', mapping: 'unknown' });
  return routes;
}

function dataFor(object: WordObject, ctx: Context) {
  if (object.kind === 'table' && !ctx.tableContracts.has(object.sourceId)) {
    renderWordTableFlow(projectWordTable(object, ctx, new Set()), ctx, newFlow());
  }
  return {
    ...(singleWordPayload(object.attributes.embeddedSources) && { payload: { route: wordEvidencePath(object.route, 'payload.bin'), format: 'original' } }),
    object, representations: reps(object, ctx), issues: ctx.graph.issues.filter(issue => (issue.sourceId ?? issue.ownerId) === object.sourceId || object.issueIds.includes(issue.id)),
    ...(object.kind === 'table' ? { table: wordTableEvidence(object, ctx) } : {}),
    readingImpact: readingImpact(object, ctx), ...(visualOnly(object, ctx) ? { textReadingBoundary: { kind: 'visual-only', visualPixelsIncluded: false, savedPreviewAvailable: !!previewAsset(object, ctx), contentSemantics: 'not-inferred' } } : {}), recovery: recoveryRoutes(object, ctx),
    children: object.childIds.map(id => ({ sourceId: id, route: ctx.objects.get(id)!.route })),
    sourceEvidence: !hasSourceXml(object) ? { state: 'unavailable' } : { state: 'ready', kind: object.attributes.sourceXmlKind, completeness: object.attributes.sourceXmlCompleteness ?? 'full-subtree', byteIdenticalToSource: false, route: wordEvidencePath(object.route, 'source.xml') },
  };
}

function recovery(object: WordObject, ctx: Context) {
  const routes = recoveryRoutes(object, ctx), primary = routes[0]!, route = primary.route;
  const targets = routes.map(item => ({ ...item, uri: ref(ctx, item.route, item.kind, item.kind === 'saved-preview' || item.kind === 'isolated-drawing-render' ? 'image' : item.route.endsWith('.json') ? 'data' : 'text') }));
  const byUri = new Map<string, string[]>();
  for (const { uri, kind, containsPayload, mapping } of targets) {
    const labels = byUri.get(uri) ?? [];
    labels.push(`${kind} (payload=${containsPayload}, mapping=${mapping})`);
    byUri.set(uri, labels);
  }
  const source = hasSourceXml(object) ? ref(ctx, wordEvidencePath(object.route, 'source.xml'), 'Reserialized source fragment', 'source') : undefined;
  const reasons = conversionReasons(object, ctx);
  const sourceData = Array.isArray(object.attributes.embeddedSources) ? object.attributes.embeddedSources.filter(record) : [];
  const data = ref(ctx, wordEvidencePath(object.route), 'Object details', 'data');
  const evidence = sourceData.map(item => `Embedded source: ${String(item.part)}; ${String(item.bytes)} bytes; SHA-256 ${String(item.sha256)}; ${item.encoding === 'base64' ? 'exact bytes in embeddedSources[].data (base64) in object record.json' : item.encoding === 'package-part' ? 'exact bytes are this part of the source package and are copied into object/document export bundles' : String(item.reason ?? 'retained in original package')}`);
  const plain = (text: string): PrintedEntry => ({ text });
  const body = printedLines([
    plain(`Source object: ${object.route}`), ...reasons.map(reason => plain(`Conversion: ${diagnosticText(reason)}`)), ...evidence.map(plain),
    ...(typeof object.attributes.savedPage === 'number' ? [plain(`Saved pagination evidence: saved-page ${object.attributes.savedPage} (from explicit Word pagination marks; rendered layout pagination may differ)`)] : []),
    plain('Document layout is an unverified fallback; object-to-page mapping is unknown and rendering may omit this object'),
    ...(typeof object.attributes.instruction === 'string' && object.attributes.instruction.trim() ? [plain('Field instruction is retained in object.attributes.instruction in record.json; it is not executed')] : []),
    ...Array.from(byUri, ([uri, labels], i) => ({
      text: labels.join(', ') + ': ' + (i === 0 ? 'read ' + jsonLine({ file_path: uri }) : uri), uris: [uri],
    })),
    ...(!byUri.has(data) ? [{ text: `Object details: ${data}`, uris: [data] }] : []),
    { text: `Source evidence: ${source ? source + ' (reserialized fragment, not original byte slice)' : 'unavailable'}`, uris: [source] },
  ], ctx);
  return textResource(body.lines, ctx, { sourceId: object.sourceId, target: route, mapping: primary.mapping, routes: targets, reasons, embeddedSources: sourceData.map(({ data: _data, ...metadata }) => metadata) }, undefined, undefined, body.printed);
}

export function compareWordIssueGroups(a: { impact?: AlertImpact; count?: number; code: string },
  b: { impact?: AlertImpact; count?: number; code: string }): number {
  const rank = (impact?: AlertImpact) => impact === 'blocking' ? 0 : impact === 'degraded' ? 1 : impact === 'deferred-visual' ? 2 : 3;
  return rank(a.impact) - rank(b.impact) || (b.count ?? 0) - (a.count ?? 0) || a.code.localeCompare(b.code);
}

function symbolConflictDetails(issue: WordIssue) {
  if (issue.code !== 'SYMBOL_PUA_CONFLICT' || !record(issue.details) || !Array.isArray(issue.details.mappings)) return;
  const mapping: unknown = issue.details.mappings[0];
  if (!record(mapping) || !isFontPuaConflict(mapping.conflict)) return;
  return { count: issue.details.mappings.length, params: describeFontPuaConflict(mapping.conflict) };
}

function issueGroupKey(impact: AlertImpact, issue: { code: string; severity?: string }) {
  return `${impact}:${issue.severity ?? 'warning'}:${issue.code}`;
}

function issueSummary(ctx: Context, examples?: Map<string, WordIssue>) {
  const loss = knownLossEvidence(ctx);
  const groups = new Map<string, { code: string; count: number; sourceIds: Set<string>; lossEvidence: Set<string>; reportedKnownLossIssueCount: number; impact: AlertImpact; message: string; severity: string; params?: AlertParams }>();
  for (const issue of ctx.graph.issues) {
    const id = issue.sourceId ?? issue.ownerId, object = id ? ctx.objects.get(id) : undefined;
    const metadata = /^(?:THEME_FONT_|STYLE_|PACKAGE_PART_|DRAWING_LAYOUT_)/.test(issue.code);
    const conflict = symbolConflictDetails(issue), visibleConflict = conflict && object && !excluded(object);
    const impact: AlertImpact = issue.knownLoss ? 'blocking' : visibleConflict || issue.code === 'DOC_CFB_RECOVERY' ? 'degraded'
      : metadata ? 'none' : object ? readingImpact(object, ctx) : 'none';
    const key = issueGroupKey(impact, issue);
    if (!groups.has(key)) examples?.set(key, issue);
    const group = groups.get(key) ?? { code: issue.code, count: 0, sourceIds: new Set<string>(), lossEvidence: new Set<string>(), reportedKnownLossIssueCount: 0, impact, message: issue.message, severity: issue.severity ?? 'warning' };
    group.count += conflict?.count ?? 1;
    if (conflict) group.params ??= conflict.params;
    if (id) group.sourceIds.add(id); if (issue.knownLoss) group.reportedKnownLossIssueCount++;
    const evidence = id ? `source:${id}` : `issue:${issue.id}`;
    if (impact !== 'none' && loss.has(evidence)) group.lossEvidence.add(evidence);
    groups.set(key, group);
  }
  return [...groups.values()].sort(compareWordIssueGroups)
    .map(({ sourceIds, lossEvidence, ...group }) => ({ ...group, knownLossCount: lossEvidence.size, sourceIds: [...sourceIds] }));
}

function sourceAlerts(ctx: Context) {
  for (const group of issueSummary(ctx)) {
    alert(ctx, group.code, `Source issue ${group.code}; see issues.txt.`, group.severity,
      {
        impact: group.impact, count: group.count, source: `${WORD_ISSUE_SOURCE}${group.impact}-${group.severity}`,
        sourceIds: group.sourceIds,
        ...(group.params && { params: group.params }),
      });
  }
}

function objectsIndexResource(ctx: Context) {
  const lines = [
    `[Summary] Word source objects ledger | ${ctx.graph.objects.length} total objects | ${ctx.graph.stories.length} ${ctx.graph.stories.length === 1 ? 'story' : 'stories'}`,
    '[Stories]',
  ];
  for (const story of ctx.graph.stories) {
    lines.push(`- ${story.kind}: ${displayRoute(wordStoryPath(story.route) + 'reading.txt')} (${story.rootIds.length} source root${story.rootIds.length === 1 ? '' : 's'})`);
  }
  lines.push('[Objects]');
  for (const object of ctx.graph.objects) {
    lines.push(`- ${object.kind} · ${wordEvidencePath(object.route)}`);
  }
  return textResource(boundedText(lines.join('\n'), ctx), ctx);
}

interface IndexHeadingEntry {
  startLine: number;
  text: string;
}

interface IndexRouteSpan {
  startLine: number;
  endLine: number;
  kind: 'table' | 'figure' | 'equation';
  route: string;
}

function classifyIndexSpan(route: string): Pick<IndexRouteSpan, 'kind'> | undefined {
  if (!route.startsWith('body/')) return undefined;
  if (/^body\/tables\/[1-9]\d*$/.test(route)) return { kind: 'table' };
  if (/^body\/figures\/[1-9]\d*$/.test(route)) return { kind: 'figure' };
  if (/^body\/equations\/[1-9]\d*$/.test(route)) return { kind: 'equation' };
  return undefined;
}

function collectIndexBodyStats(ctx: Context, body?: Flow, headinglessLines?: number): {
  totalLines: number;
  lead: string;
  headings: IndexHeadingEntry[];
  spans: IndexRouteSpan[];
} {
  const headings: IndexHeadingEntry[] = [];
  const spans: IndexRouteSpan[] = [];
  if (body) {
    for (const block of body.blocks) {
      if (block.heading || block.label === 'title' || block.label === 'section_header') {
        headings.push({
          startLine: block.startLine,
          text: (block.headingText ?? body.lines[block.startLine - 1] ?? '').trim().slice(0, 120),
        });
      }
    }
    for (const span of body.spans) {
      const classified = classifyIndexSpan(span.route);
      if (classified) {
        spans.push({ startLine: span.startLine, endLine: span.endLine, route: span.route, ...classified });
      }
    }
    return { totalLines: body.lines.length, headings, spans, lead: unitTitle(body.lines, 1, body.lines.length, undefined, 'word').text };
  }

  // Stream root blocks one by one so large documents do not materialize the entire body AST or full lines[] in RAM.
  const flow = newFlow();
  let lead = '';
  let tableLegendSentinel: Flow['generated'][number] | undefined;
  for (const id of rootIds(ctx)) {
    const baseLine = flow.lineCount;
    const blocks = projectWordBlocks([id], ctx);
    renderWordBlocksToFlow(blocks, ctx, flow);
    if (!lead) lead = unitTitle(flow.lines, 1, flow.lines.length, undefined, 'word').text;
    if (headinglessLines !== undefined && lead) break;
    for (const block of flow.blocks) {
      if (block.heading || block.label === 'title' || block.label === 'section_header') {
        const localIdx = block.startLine - 1 - baseLine;
        headings.push({
          startLine: block.startLine,
          text: (block.headingText ?? flow.lines[localIdx] ?? '').trim().slice(0, 120),
        });
      }
    }
    for (const span of flow.spans) {
      const classified = classifyIndexSpan(span.route);
      if (classified) {
        spans.push({ startLine: span.startLine, endLine: span.endLine, route: span.route, ...classified });
      }
    }
    if (!tableLegendSentinel) {
      tableLegendSentinel = flow.generated.find(entry => entry.reason === 'table coordinate legend');
    }
    flow.lines.length = 0;
    flow.blocks.length = 0;
    flow.spans.length = 0;
    flow.tableContexts.length = 0;
    flow.referenceLines?.clear();
    flow.generated.length = 0;
    if (tableLegendSentinel) flow.generated.push(tableLegendSentinel);
  }
  return { totalLines: headinglessLines ?? flow.lineCount, headings, spans, lead };
}

export function projectWordIndex(graph: WordGraph, options: WordProjectionOptions, headinglessLines?: number) {
  return indexResource(buildContext(graph, options), undefined, headinglessLines);
}

function indexResource(ctx: Context, body?: Flow, headinglessLines?: number) {
  const { totalLines, headings, spans, lead } = collectIndexBodyStats(ctx, body, headinglessLines);
  const format = String(ctx.graph.source?.originalFormat ?? ctx.graph.source?.format ?? 'docx').toUpperCase();
  const isDoc = format === 'DOC';
  const summary = issueSummary(ctx);
  const { blocking, degraded } = wordIssueCounts(summary);
  const knownLoss = textKnownLoss(ctx);
  const limitations = [blocking && blocking + ' blocking', degraded && degraded + ' degraded'].filter(Boolean);
  const quality = knownLoss ? 'known-loss' : 'not-verified';
  const hiddenInfo = wordHiddenSummary(ctx.graph.objects);
  const revisions = hiddenInfo.count;
  const lines: string[] = [
    `[Summary] ${format} · ${totalLines} body lines · ${quality}`,
    '[Units]',
  ];
  if (headings.length) {
    const buckets = headings.map((heading, i) => ({
      startLine: heading.startLine,
      endLine: i + 1 < headings.length ? headings[i + 1]!.startLine - 1 : totalLines,
      headingText: stripInlineMarkup(heading.text, undefined, true, 'word').text.replace(/^#{1,6}\s+/u, '').trim() || heading.text,
      tables: new Set<string>(),
      figures: new Set<string>(),
      equations: new Set<string>(),
    }));
    // Binary-search starting heading for each filtered span instead of O(H * S) nested scan.
    for (const span of spans) {
      let lo = 0;
      let hi = buckets.length;
      while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        if (buckets[mid]!.endLine < span.startLine) lo = mid + 1;
        else hi = mid;
      }
      for (let i = lo; i < buckets.length; i++) {
        const bucket = buckets[i]!;
        if (bucket.startLine > span.endLine) break;
        if (span.endLine < bucket.startLine || span.startLine > bucket.endLine) continue;
        if (span.kind === 'table') {
          bucket.tables.add(span.route);
        } else if (span.kind === 'figure') {
          bucket.figures.add(span.route);
        } else {
          bucket.equations.add(span.route);
        }
      }
    }
    for (const bucket of buckets) {
      const extras: string[] = [];
      if (bucket.tables.size) extras.push(`${bucket.tables.size} table${bucket.tables.size === 1 ? '' : 's'}`);
      if (bucket.figures.size) extras.push(`${bucket.figures.size} figure${bucket.figures.size === 1 ? '' : 's'}`);
      if (bucket.equations.size) extras.push(`${bucket.equations.size} equation${bucket.equations.size === 1 ? '' : 's'}`);
      const extraTag = extras.length ? ` [${extras.join(', ')}]` : '';
      lines.push(`- ${bucket.headingText} — lines ${bucket.startLine}-${bucket.endLine}${extraTag}`);
    }
  }

  if (!headings.length) {
    const name = lead ? `Body — ${lead.slice(0, 120)}` : 'Body';
    lines.push('- ' + name + (totalLines ? '' : ' · empty'));
  }
  lines.push('[Sub-resources]');
  if (revisions > 0) {
    lines.push('- Hidden & revisions (' + (hiddenInfo.summary ?? revisions) + ') · ' + 'hidden');
  }
  lines.push('- Page layout (OfficeKit) · layout');
  if (isDoc && (ctx.graph.legacy as { fieldEvidence?: { entries?: unknown[] } })?.fieldEvidence?.entries?.length) {
    lines.push('- Source fields · binary/fields');
  }
  lines.push('- Issues' + (limitations.length ? ' (' + limitations.join(', ') + ')' : '') + ' · ' + 'issues.txt');
  if (ctx.graph.objects.some(wordFormValue)) lines.push('- Form values: forms.txt');
  if (!wordLinks(ctx).next().done) lines.push('- Hyperlinks · links.txt');
  if (hasUserBookmarks(ctx)) lines.push('- Bookmarks: bookmarks.txt');
  if (ctx.graph.media?.length) lines.push('- Audio and video · media');
  if (ctx.options.embeddedDocuments?.size) {
    lines.push(`- Embedded documents (${wordEmbeddedEntries(ctx.options.embeddedDocuments).length}) · embedded`);
  }

  const commentStories = ctx.graph.stories.filter(story => story.kind === 'comment');
  if (commentStories.length) {
    const resolvedCount = commentStories.filter(s => s.attributes?.resolved === true).length;
    const openCount = commentStories.length - resolvedCount;
    lines.push(`## Comments (${commentStories.length} total: ${openCount} open, ${resolvedCount} resolved) comments.txt`);
    const byRoute = new Map(commentStories.map(s => [s.route, s]));
    const childrenByParent = new Map<string, typeof commentStories>();
    const roots: typeof commentStories = [];
    for (const story of commentStories) {
      const parentRoute = typeof story.attributes?.parentCommentRoute === 'string' ? story.attributes.parentCommentRoute : undefined;
      if (parentRoute && byRoute.has(parentRoute)) {
        const list = childrenByParent.get(parentRoute) ?? [];
        list.push(story);
        childrenByParent.set(parentRoute, list);
      } else {
        roots.push(story);
      }
    }
    // Large threads already have a dedicated reading. Short ones fit
    // directly into the index, with one address per comment.
    if (!ctx.manyComments) {
      const visited = new Set<string>();
      const emitComment = (story: (typeof commentStories)[number], depth: number) => {
        if (visited.has(story.route)) return;
        visited.add(story.route);
        const author = typeof story.attributes?.author === 'string' && escapeLine(story.attributes.author);
        const line = [storyAddress(story.route), author, story.attributes?.resolved === true && 'resolved'];
        lines.push('  '.repeat(Math.min(depth, 4)) + '- ' + line.filter(Boolean).join(' · '));
        for (const reply of childrenByParent.get(story.route) ?? []) emitComment(reply, depth + 1);
      };
      for (const root of roots) emitComment(root, 0);
      for (const story of commentStories) emitComment(story, 0);
    }
  }

  const textboxChains = new Map<string, typeof ctx.graph.stories>();
  for (const story of ctx.graph.stories) {
    if (story.kind !== 'textbox') continue;
    const chainId = story.attributes?.textboxChainId;
    const chainLength = story.attributes?.chainLength;
    if (typeof chainId === 'string' && typeof chainLength === 'number' && chainLength >= 2) {
      const list = textboxChains.get(chainId) ?? [];
      list.push(story);
      textboxChains.set(chainId, list);
    }
  }
  if (textboxChains.size) {
    lines.push('## Linked Textbox Chains');
    for (const chain of textboxChains.values()) {
      chain.sort((a, b) => Number(a.attributes?.chainIndex ?? 0) - Number(b.attributes?.chainIndex ?? 0));
      const routeSeq = chain.map(s => displayRoute(wordStoryPath(s.route) + 'reading.txt')).join(' -> ');
      lines.push(`- ${routeSeq}`);
    }
  }

  const boundary = textReadingBoundary(ctx);
  const external = boundary.stories.filter(externalReadingStory);
  if (external.length) {
    lines.push('## External Stories Outside Body');
    const byKind = new Map<string, typeof external>();
    for (const story of external) {
      const list = byKind.get(story.kind) ?? [];
      list.push(story);
      byKind.set(story.kind, list);
    }
    for (const [kind, group] of byKind) {
      if (group.length <= 3) {
        for (const story of group) {
          const chars = story.outsideBodyReadingCharacterCount;
          const size = chars ? ` (${chars} ${chars === 1 ? 'char' : 'chars'})` : '';
          lines.push(`- ${kind}${size}: ${story.route}`);
        }
      } else {
        const chars = group.reduce((sum, item) => sum + item.outsideBodyReadingCharacterCount, 0);
        lines.push(`- ${kind} (${group.length} items, ${chars} chars): ${group[0]!.route} .. ${group.at(-1)!.route}`);
      }
    }
  }
  return textResource(boundedText(lines.join('\n'), ctx), ctx);
}

function flowFor(ids: string[], ctx: Context, plain?: ReadonlyMap<number, readonly string[]>) {
  const doc = projectWordDocument(ids, ctx);
  return { doc, flow: renderWordFlow(doc, ctx, { plain }) };
}

function publicResource(route: string, ctx: Context, body?: Flow): PublishedResource | null {
  if (ctx.assets.has(route)) return ctx.assets.get(route)!;
  if (route.startsWith('media/')) return wordMediaResource(ctx.graph.media ?? [], route, ctx.options.uri,
    { lineWidth: ctx.width, maxViewBytes: ctx.maxBytes }) ?? null;
  if (route === '' || route === 'reading.txt') {
    const flow = body ?? flowFor(rootIds(ctx), ctx).flow;
    return textResource(flow.lines, ctx, ctx.graph, flow.blocks, flow.spans, undefined, undefined, flow.tableContexts, flow.tableRows);
  }
  if (route === 'index.txt') return indexResource(ctx, body);
  const field = route === 'forms.txt' ? 'form' : route === 'bookmarks.txt' ? 'bookmark' : documentField(route);
  if (field && !route.includes('/')) return wordFields(ctx, field, roots => flowFor(roots, ctx).flow.lines,
    ids => bookmarkLines(ctx, body, ids));
  if (route === 'meta/objects/index.txt') return objectsIndexResource(ctx);
  if (route === 'meta/ir.json') return jsonResource(ctx.graph, ctx);
  if (route === 'meta/report.json') {
    const summary = issueSummary(ctx);
    return jsonResource({
      provenance: projectWordMetadata(ctx.graph, ctx.options, textKnownLoss(ctx)).raw,
      summary,
      issues: ctx.graph.issues,
      diagnostics: ctx.graph.diagnostics ?? [],
      coverage: coverage(ctx),
    }, ctx);
  }
  if (route === 'meta/source-map.json') {
    const map = sourceMap(ctx, body ?? flowFor(rootIds(ctx), ctx).flow, 'reading.txt');
    const orderedSpans = [...map.spans].sort((a, b) => a.startLine - b.startLine || a.endLine - b.endLine).map(formatWordSourceMapSpan);
    const compactRaw = { ...map, spans: orderedSpans };
    const lines: string[] = [];
    let bytes = 0;
    for (const line of compactWordSourceMapLines(compactRaw)) {
      bytes += Buffer.byteLength(line) + (lines.length ? 1 : 0);
      if (lines.length >= ctx.maxLines || bytes > ctx.maxBytes) fail('Word resource exceeds its byte or line budget.', true);
      lines.push(line);
    }
    return textResource(lines, ctx, compactRaw);
  }
  if (route === 'issues.txt') {
    const examples = new Map<string, WordIssue>();
    const summary = issueSummary(ctx, examples);
    const counts = wordIssueCounts(summary);
    const lines = ['[Actionable Gaps]'];
    const add = diagnosticWriter(lines);
    const formulaGroups = new Map<string, Set<string>>();
    for (const group of summary) {
      if (group.impact === 'none') continue;
      const issue = examples.get(issueGroupKey(group.impact, group))!;
      const id = issue.sourceId ?? issue.ownerId ?? 'document', object = ctx.objects.get(id);
      if (isFormulaIssue(issue.code) && group.sourceIds.length === group.count) {
        const details = group.sourceIds.map(id => {
          const owner = ctx.objects.get(id);
          const rep = owner && !excluded(owner) ? reading(owner, ctx) : undefined;
          if (!owner || rep?.kind !== 'latex' || rep.sourceCoverage !== 'partial') return;
          const gaps = formulaGaps(content(rep) ?? '');
          if (gaps.length) return { route: wordEvidencePath(owner.route), label: gaps.sort().join(', ') };
        });
        if (details.every(detail => !!detail)) {
          for (const { route, label } of details) {
            const affected = formulaGroups.get(label) ?? new Set();
            affected.add(route);
            formulaGroups.set(label, affected);
          }
          continue;
        }
      }
      const conflict = symbolConflictDetails(issue);
      const selection = conflict && conflict.count > 1 ? 'For one occurrence, reading uses' : 'Reading uses';
      const message = conflict
        ? `${conflict.count} conflicting source ${conflict.count === 1 ? 'character' : 'characters'}. ${selection} ${conflict.params.selected}`
          + (conflict.params.alternatives ? ' (also ' + conflict.params.alternatives + ')' : '')
        : issue.message;
      const objects = group.sourceIds.length;
      const scope = objects > 1 && objects !== group.count ? ` · ${objects} objects` : '';
      const address = object ? ` · ${objects > 1 ? 'example ' : ''}${wordEvidencePath(object.route)}` : '';
      const count = group.count > 1 ? ' ×' + group.count : '';
      add(`- ${group.impact} ${group.code}${count}${scope}${address}`, issue.code, message);
    }
    for (const [label, routes] of formulaGroups) {
      const example = routes.values().next().value;
      const scope = routes.size === 1 ? '' : ' ×' + routes.size;
      lines.push('- Partial formula' + scope + ' · ' + label + (example ? ' · ' + (routes.size > 1 ? 'example ' : '') + example : ''));
    }
    if (lines.length === 1) lines.push('No actionable gaps recorded');
    const total = ctx.graph.issues.length;
    const other = counts.none + counts['deferred-visual'];
    lines.push(...issueLedgerFooter(counts, '', other ? `${total} source issue${total === 1 ? '' : 's'}` : ''));
    return textResource(boundedText(lines.join('\n'), ctx), ctx, { summary, issues: ctx.graph.issues });
  }
  if (route === 'hidden/reading.txt') {
    const items = ctx.graph.objects.filter(object => {
      const kind = wordHiddenKind(object);
      if (kind) return true;
      return object.kind === 'textbox' && object.attributes.hidden === true;
    });
    const lines: string[] = [];
    for (const object of items) {
      const { revision, text, altText, storyRef } = object.attributes;
      const details = record(revision) ? revision : {};
      const label = wordHiddenKind(object) ?? 'hidden';
      let value = typeof text === 'string' ? text : reps(object, ctx).map(content).filter(Boolean).join(' ');
      if (!value && typeof storyRef === 'string') {
        const story = ctx.stories.get(storyRef);
        if (story) {
          const { flow } = flowFor(story.rootIds, { ...ctx, options: { ...ctx.options, review: true } });
          value = flow.lines.join(' ');
        }
      }
      if (!value && typeof altText === 'string' && altText.trim()) value = altText.trim();
      if (!value && object.kind === 'drawing') value = '[drawing]';
      if (!value) continue;
      const meta = [label, details.author, details.date].filter(Boolean).join(', ');
      lines.push(`[${meta}] ${value}`);
    }
    return textResource(boundedText(lines.join('\n') || '(No hidden content in this document)', ctx), ctx, items);
  }
  if (route === 'all/reading.txt') {
    const reviewCtx = { ...ctx, options: { ...ctx.options, review: true } }, { flow } = flowFor(rootIds(ctx), reviewCtx);
    return textResource(flow.lines, reviewCtx, { graph: ctx.graph, projection: 'all' }, flow.blocks, flow.spans, undefined, undefined, flow.tableContexts, flow.tableRows);
  }
  if (route === 'layout/index.txt') return textResource(boundedText('Document layout has not been materialized. Request this resource through the Office layout provider; object-to-page correspondence remains unknown', ctx), ctx, { state: 'not-requested', materialize: 'document-layout', mapping: 'unknown' });
  const story = ctx.graph.stories.find(item => route === `${wordStoryPath(item.route)}reading.txt`);
  if (story) {
    const headerLines: string[] = [];
    if (story.kind === 'comment') {
      const header = commentHeader(story);
      if (header) headerLines.push(header);
    } else if (story.kind === 'textbox') {
      const chain = textboxChainSuffix(story);
      if (chain) headerLines.push('[linked textbox · ' + chain + ']');
    }
    const before = headerLines.length ? new Map([[0, boundedText(headerLines.join('\n'), ctx)]]) : undefined;
    const { flow } = flowFor(story.rootIds, ctx, before);
    return textResource(flow.lines, ctx, { story, sourceIds: story.rootIds }, flow.blocks, flow.spans, undefined, undefined, flow.tableContexts, flow.tableRows);
  }
  const slash = route.lastIndexOf('/'), base = wordSourceOwner(route), leaf = route.slice(slash + 1), object = ctx.routes.get(base);
  if (!object) return null;
  if (leaf === IMAGE_RESOURCE_LEAF) return previewAsset(object, ctx) ?? null;
  if (leaf === 'record.json') {
    const candidates = reps(object, ctx).filter(rep => content(rep) !== undefined && (!isAdmittedWordRepresentation(rep) || rep.role === 'candidate'));
    const detail = recovery(object, ctx);
    if (object.kind === 'field') ctx.fieldScope = object.sourceId;
    const reading = ['cell', 'paragraph', 'field'].includes(object.kind) ? flowFor([object.sourceId], ctx).flow.lines : undefined;
    return jsonResource({ ...dataFor(object, ctx), reading, candidates, recoveryDetails: detail.raw, recoveryText: detail.lines }, ctx);
  }
  if (leaf === 'payload.bin') {
    const payload = singleWordPayload(object.attributes.embeddedSources);
    if (!payload) return null;
    return textResource([`Embedded source bytes (${payload.bytes} bytes). Use export with format="original" for this URI.`], ctx,
      { bytes: payload.bytes, sha256: payload.sha256 });
  }
  if (leaf === 'source.xml') {
    const xml = ctx.options.sourceXml?.get(object.sourceId);
    if (xml === undefined) return null;
    const boundaries = object.attributes.sourceXmlKind === 'reserialized-bookmark-range';
    const label = boundaries ? 'Reserialized bookmark boundaries in a generated range wrapper; original EQ instruction is in record.json' : 'Reserialized source subtree; not byte-identical to original part';
    return textResource(boundedText(`[${label}]\n${xml}`, ctx), ctx, {
      text: xml, sourceId: object.sourceId, locator: object.locator,
      kind: boundaries ? 'reserialized-bookmark-range' : 'reserialized-subtree', byteIdenticalToSource: false,
    });
  }
  if (leaf === 'latex.txt') {
    const rep = reading(object, ctx);
    if (!rep || !(rep.kind === 'latex' || typeof rep.latex === 'string')) throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', 'No LaTeX representation exists for this source object; inspect its source and recovery resources.', { stage: 'project-word', reason: 'word-latex-unavailable' });
    if (excluded(object)) alert(ctx, 'MATH_EXCLUDED_SOURCE', 'This LaTeX describes stored math excluded from the current reading view; enclosing field instructions were not evaluated.');
    return textResource(boundedText(content(rep)!, ctx), ctx, { sourceId: object.sourceId, representation: rep });
  }
  if (leaf === 'reading.txt') {
    const graph = wordRelations(object, ctx);
    const drawingLines = graph ? relationLines(graph, { width: ctx.width }) : diagramLines(object, ctx);
    if (drawingLines) {
      const lines = boundedText(drawingLines.join('\n'), ctx);
      const result = textResource(lines, ctx, graph ?? object.attributes.vectorLayout ?? object.attributes.binaryDiagram);
      if (lines.length && (hasSourceXml(object) || object.attributes.binaryDiagram) && object.attributes.drawingLocator) {
        result.alerts.push({ code: 'WORD_DRAWING_PREVIEW', severity: 'info', message: 'Isolated drawing available for visual verification.',
          params: { route: wordObjectImageRoute(object), ...(!!object.attributes.binaryDiagram && { schematic: true }) }, lines: [{ start: 1, end: lines.length }] });
      }
      return result;
    }
    if (object.kind === 'drawing' && object.attributes.drawingKind === 'chart') {
      return chartGrid(object.attributes.chart, route, { ...ctx.options.grid, maxLineChars: ctx.width,
        maxViewBytes: ctx.maxBytes, cellPath: () => wordEvidencePath(base) }) ?? null;
    }
    if (object.kind === 'field') ctx.fieldScope = object.sourceId;
    const { flow } = flowFor([object.sourceId], ctx);
    const raw = dataFor(object, ctx);
    const result = textResource(flow.lines, ctx, raw, flow.blocks, flow.spans, undefined, undefined, flow.tableContexts, flow.tableRows);
    if (raw.table) result.table = raw.table;
    return result;
  }
  if (leaf === 'table.html' && object.kind === 'table') {
    const { markup, printed } = htmlWithReferences(object, ctx);
    return textResource(boundedText(markup, ctx), ctx, { text: markup, sourceId: object.sourceId }, undefined, undefined, printed);
  }
  return null;
}

export function projectWordCoverage(graph: WordGraph, options: WordProjectionOptions) {
  return coverage(buildContext(graph, options));
}
export type WordCoverage = ReturnType<typeof coverage>;

export function projectWordResource(graph: WordGraph, route: string, options: WordProjectionOptions): PublishedResource | null {
  return publicResource(route, buildContext(graph, options));
}

export function wordResourceProjector(graph: WordGraph, options: WordProjectionOptions) {
  const indexed = buildContext(graph, options);
  return (route: string): PublishedResource | null => publicResource(route, {
    ...indexed,
    refs: new Map(), alerts: new Map(), alertSources: new Map(), requests: new Set(), resourceMarkers: new Map(),
    tableContracts: new Map(), refRoutes: new Map(), markerOwners: new Map(), shortNotes: new Map(),
  });
}

function noteAdjacentTextboxes(ctx: Context, { blocks }: WordProjectedDocument) {
  if (ctx.graph.source?.originalFormat !== 'doc' || !ctx.graph.stories.some(story => story.kind === 'textbox')) return;
  const sources = new Set<string>();
  for (const [i, block] of blocks.entries()) {
    if (!('parts' in block) || !block.parts.some(part => part.math && !part.anchoredTo
      && /\\left\\\{.*\\begin\{(?:gathered|matrix)\}/su.test(part.text))) continue;
    for (const adjacent of blocks.slice(Math.max(0, i - 1), i + 2)) {
      if (!('parts' in adjacent)) continue;
      for (const part of adjacent.parts) {
        if (!part.generated || part.text !== '[textbox: ' || !/[<>≤≥=]/u.test(part.inlineMarker?.text ?? '')) continue;
        const owner = ctx.objects.get(part.ids.at(-1)!);
        if (owner?.kind !== 'textbox' || floatingAnchor(owner) !== adjacent.object.sourceId) continue;
        sources.add(block.object.sourceId);
        sources.add(owner.sourceId);
      }
    }
  }
  if (sources.size) alert(ctx, 'WORD_EQUATION_ADJACENT_TEXTBOX',
    'Grouped equation beside separate text boxes', 'info', { sourceIds: [...sources] });
}

function readingContext(graph: WordGraph, options: WordProjectionOptions, plain?: ReadonlyMap<number, readonly string[]>) {
  const ctx = buildContext(graph, options);
  sourceAlerts(ctx);
  const sourceAlertCount = ctx.alerts.size;
  const { doc, flow: body } = flowFor(rootIds(ctx), ctx, plain);
  noteAdjacentTextboxes(ctx, doc);
  const readingAlertCount = ctx.alerts.size;
  const bodyReferenceCount = ctx.refs.size;
  const documentReferenceUris = [
    ref(ctx, 'index.txt', 'Word content index', 'index'),
    ref(ctx, 'issues.txt', 'Complete issue ledger', 'issues'),
  ];
  if (graph.media?.length) documentReferenceUris.push(ref(ctx, 'media/index.txt', 'Embedded audio and video', 'text'));
  if (graph.objects.some(reviewObject)) {
    documentReferenceUris.push(ref(ctx, 'all/reading.txt', 'All content including revisions and hidden items', 'text'));
    alert(ctx, 'WORD_CURRENT_CONTENT_VIEW', 'Visible reading includes stored insertions. Hidden text and deletions are available via content="hidden" or content="all".', 'info');
  }
  const readingReferenceCount = ctx.refs.size;
  for (const story of graph.stories) if (!['body', 'textbox'].includes(story.kind)
    && story.attributes?.excluded !== true && story.attributes?.excludedFromDefault !== true) {
    const route = `${displayRoute(wordStoryPath(story.route) + 'reading.txt')}`;
    if (!ctx.refs.has(ctx.options.uri(route))) ref(ctx, route, `${story.kind} story`, 'story');
  }
  return { ctx, body, sourceAlertCount, readingAlertCount, bodyReferenceCount, readingReferenceCount, documentReferenceUris };
}

export function projectWordReadingBatch(graph: WordGraph, options: WordProjectionOptions, plain: ReadonlyMap<number, readonly string[]>) {
  const { ctx, body, sourceAlertCount, readingAlertCount, bodyReferenceCount, readingReferenceCount, documentReferenceUris } =
    readingContext(graph, options, plain);
  const projected = textResource(body.lines, ctx, undefined, body.blocks, body.spans, undefined, Infinity, body.tableContexts, body.tableRows);
  return {
    ...projected, coverage: coverage(ctx), assets: ctx.assets,
    sourceAlerts: projected.alerts.slice(0, sourceAlertCount),
    readingAlerts: projected.alerts.slice(sourceAlertCount, readingAlertCount),
    documentAlerts: projected.alerts.slice(readingAlertCount),
    bodyReferences: projected.references.slice(0, bodyReferenceCount),
    documentReferences: documentReferenceUris.map(uri => projected.references.find(reference => reference.uri === uri)!),
    storyReferences: projected.references.slice(readingReferenceCount),
  };
}

export function projectWordReading(graph: WordGraph, options: WordProjectionOptions, onMetadataQuality?: (knownLoss: boolean) => void): TextResource & { coverage: WordCoverage } {
  const { ctx, body } = readingContext(graph, options);
  const result = {
    ...textResource(body.lines, ctx, graph, body.blocks, body.spans, undefined, undefined, body.tableContexts, body.tableRows),
    coverage: coverage(ctx), processedUnits: graph.objects.length, totalUnits: graph.objects.length, sealed: true,
  };
  onMetadataQuality?.(textKnownLoss(ctx));
  return result;
}

export function projectWord(graph: WordGraph, options: WordProjectionOptions): WordProjection {
  const { ctx, body } = readingContext(graph, options);
  const map = sourceMap(ctx, body, options.review ? 'all/reading.txt' : 'reading.txt'), covered = coverage(ctx);
  const resources: [string, PublishedResource][] = [...ctx.assets.entries()];
  const readingRes = textResource(body.lines, ctx, graph, body.blocks, body.spans, undefined, undefined, body.tableContexts, body.tableRows);
  const portableCtx: Context = {
    ...ctx, portable: true, drawingGroups: undefined, refs: new Map(ctx.refs), refRoutes: new Map(ctx.refRoutes),
    resourceMarkers: new Map(ctx.resourceMarkers), requests: new Set(ctx.requests),
  };
  const portableDoc = projectWordDocument(rootIds(ctx), portableCtx);
  return {
    ...readingRes, blocks: body.blocks, references: readingRes.references, alerts: readingRes.alerts,
    resources, sourceMap: map, coverage: covered, materializeOwnerIds: [...ctx.requests], raw: graph,
    html: renderWordHtmlBlocks(portableDoc.blocks, portableCtx),
    markdown: renderWordMarkdownBlocks(portableDoc.blocks, portableCtx),
    processedUnits: graph.objects.length, totalUnits: graph.objects.length, sealed: true,
  };
}

export function exportWordGraph(graph: WordGraph, scope?: string): WordGraph {
  let selected = graph.objects;
  let stories = graph.stories;
  const paragraphShells = new Set<string>(), fieldScopeParents = new Map<string, string>();
  const prunedXml = new Set<string>();
  const sourceOrder = new Map<string, number>();
  if (scope && !['', 'reading.txt', 'meta/ir.json', 'all/reading.txt'].includes(scope)) {
    const route = wordSourceOwner(scope);
    const owner = wordObjectForKey(graph, route);
    const story = graph.stories.find(item => item.route === route);
    if (!owner && !story) throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', 'Word JSON export scope does not exist.', { reason: 'word-export-scope' });
    const ids = new Set<string>(), byId = new Map(graph.objects.map(object => [object.sourceId, object]));
    const byStory = new Map(graph.stories.map(item => [item.id, item])), referencedStories = new Set<string>();
    const walk = (id: string) => {
      if (ids.has(id)) return;
      const object = byId.get(id); if (!object) return;
      if (owner?.kind === 'field' && object !== owner && (!object.childIds.length || nontext.has(object.kind)) && !fieldContainsSource(owner, object)) return;
      ids.add(id);
      for (const child of object.childIds) { walk(child); if (!ids.has(child) || prunedXml.has(child)) prunedXml.add(id); }
      if (typeof object.attributes.storyRef === 'string') {
        const target = byStory.get(object.attributes.storyRef);
        if (target) { referencedStories.add(target.id); for (const root of target.rootIds) walk(root); }
      }
    };
    for (const id of owner ? [owner.sourceId] : story!.rootIds) walk(id);
    if (owner?.kind === 'field') {
      const pending = graph.stories.flatMap(item => item.rootIds).reverse();
      while (pending.length) {
        const id = pending.pop()!;
        if (sourceOrder.has(id)) continue;
        sourceOrder.set(id, sourceOrder.size);
        const object = byId.get(id);
        if (object) for (let i = object.childIds.length - 1; i >= 0; i--) pending.push(object.childIds[i]!);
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
        if (ancestor) { ids.add(ancestor.sourceId); paragraphShells.add(ancestor.sourceId); fieldScopeParents.set(id, ancestor.sourceId); }
      }
    }
    selected = graph.objects.filter(object => ids.has(object.sourceId));
    const selectedStories = new Set(selected.map(object => object.storyId));
    stories = graph.stories.filter(item => referencedStories.has(item.id) || selectedStories.has(item.id)).map(item => ({ ...item, rootIds: item.rootIds.filter(id => ids.has(id)) }));
  }
  const ids = new Set(selected.map(object => object.sourceId));
  const representations = graph.representations.filter(rep => ids.has(rep.ownerId ?? rep.sourceId ?? '') && isAdmittedWordRepresentation(rep) && rep.role !== 'candidate');
  const admitted = new Set(representations.map(rep => rep.id));
  const scoped = !!scope && !['', 'reading.txt', 'meta/ir.json', 'all/reading.txt'].includes(scope);
  const issues = graph.issues.filter(issue => scoped ? ids.has(issue.sourceId ?? issue.ownerId ?? '') : true);
  const issueIds = new Set(issues.map(issue => issue.id));
  if (!scoped) {
    const objects = selected.map(object => {
      const representationIds = object.representationIds.filter(id => admitted.has(id));
      const filteredIssues = object.issueIds.filter(id => issueIds.has(id));
      return representationIds.length === object.representationIds.length && filteredIssues.length === object.issueIds.length
        ? object : { ...object, representationIds, issueIds: filteredIssues };
    });
    return {
      ...graph, objects, representations, issues,
      exportProjection: { kind: 'ordinary-json', scope: scope ?? 'document', candidateRepresentationsIncluded: false },
      coverage: projectWordCoverage(graph, { uri: route => route }),
    };
  }
  const base: WordGraph = { source: graph.source, stories: [], objects: [], representations: [], issues: [], inventory: { scope: 'selected-objects', packageInventoryIncluded: false }, coverage: { scope, unit: 'source-object', count: selected.length } };
  const projectedParents = new Map(selected.map(object => [object.sourceId, fieldScopeParents.get(object.sourceId) ?? (object.parentId && ids.has(object.parentId) ? object.parentId : null)]));
  const projectedChildren = new Map(selected.map(object => [object.sourceId, object.childIds.filter(id => ids.has(id) && projectedParents.get(id) === object.sourceId)]));
  for (const object of selected) {
    const parent = projectedParents.get(object.sourceId);
    if (parent && fieldScopeParents.has(object.sourceId) && object.parentId !== parent) projectedChildren.get(parent)!.push(object.sourceId);
  }
  for (const id of paragraphShells) projectedChildren.get(id)!.sort((a, b) => sourceOrder.get(a)! - sourceOrder.get(b)!);
  const result: WordGraph = {
    ...base,
    stories: stories.map(story => ({ id: story.id, route: story.route, kind: story.kind, rootIds: story.rootIds })),
    objects: selected.map(object => {
      const value = { ...object, attributes: { ...object.attributes }, parentId: projectedParents.get(object.sourceId)!, childIds: projectedChildren.get(object.sourceId) ?? [], representationIds: object.representationIds.filter(id => admitted.has(id)), issueIds: object.issueIds.filter(id => issueIds.has(id)) };
      if (paragraphShells.has(object.sourceId)) {
        value.attributes = { sourceParagraphAttributes: { ...object.attributes }, sourceXmlCompleteness: 'selected-descendants', projectionRole: 'field-scope-paragraph', excludedFromDefault: object.attributes.excludedFromDefault === true };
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
    }),
    representations, issues,
    exportProjection: { kind: 'ordinary-json', scope: scope ?? 'document', candidateRepresentationsIncluded: false },
  };
  const sourceById = new Map(selected.map(object => [object.sourceId, object]));
  for (const story of result.stories) {
    const roots = new Set(story.rootIds);
    for (const id of paragraphShells) if (sourceById.get(id)?.storyId === story.id && projectedParents.get(id) === null) roots.add(id);
    for (const object of result.objects) if (object.storyId === story.id && object.parentId === null) roots.add(object.sourceId);
    story.rootIds = [...roots];
    if (paragraphShells.size) story.rootIds.sort((a, b) => sourceOrder.get(a)! - sourceOrder.get(b)!);
  }
  const evidence: WordGraph = {
    ...result,
    objects: result.objects.map(object => ({ ...object, representationIds: sourceById.get(object.sourceId)!.representationIds })),
    representations: graph.representations.filter(rep => ids.has(rep.ownerId ?? rep.sourceId ?? '')),
  };
  return { ...result, coverage: projectWordCoverage(evidence, { uri: route => route }) };
}

export interface WordPortableExportSession {
  raw: WordGraph;
  references: ResourceReference[];
  alerts: ResourceAlert[];
  render(format?: 'all' | 'text' | 'html' | 'markdown', uri?: UriResolver, title?: string): WordPortableProjection;
}

export function prepareWordPortableExport(graph: WordGraph, route: string, options: WordProjectionOptions): WordPortableExportSession | null {
  const fullOptions = {
    ...options, maxTableRowBytes: Number.MAX_SAFE_INTEGER, review: route === 'all/reading.txt' || options.review,
    grid: { ...options.grid, maxCellCharacters: Number.MAX_SAFE_INTEGER },
  };
  const ctx = buildContext(graph, fullOptions), ids = scopeIds(route, ctx);
  if (!ids) return null;
  ctx.portable = true;
  sourceAlerts(ctx);
  const doc: WordProjectedDocument = projectWordDocument(ids, ctx);
  const initialFlow = renderWordFlow(doc, ctx);
  const raw = exportWordGraph(graph, route);
  const idsInScope = new Set(raw.objects.map(object => object.sourceId));
  const initialReferences = storedReferences(ctx, referenceRanges(ctx, initialFlow.spans));
  const initialAlerts = storedAlerts(ctx, initialFlow.spans);
  const render = (format: 'all' | 'text' | 'html' | 'markdown' = 'all', uri?: UriResolver, title?: string): WordPortableProjection => {
    const flow = uri ? renderWordFlow(doc, ctx, { uri }) : initialFlow;
    const wantHtml = format === 'all' || format === 'html';
    const wantMarkdown = format === 'all' || format === 'markdown';
    const markup = wantHtml ? renderWordHtml(doc, ctx, uri) : '';
    const markdown = wantMarkdown ? renderWordMarkdown(doc, ctx, uri) : '';
    const text = flow.lines.join('\n') + formatWordResourcesAppendix(doc, uri);
    if (Buffer.byteLength(text) > ctx.maxBytes) fail('Word text export exceeds its byte budget.', true);
    if (Buffer.byteLength(markup) > ctx.maxBytes) fail('Word HTML export exceeds its byte budget.', true);
    if (Buffer.byteLength(markdown) > ctx.maxBytes) fail('Word Markdown export exceeds its byte budget.', true);
    const map = sourceMap(ctx, flow, route);
    map.sources = map.sources.filter(source => idsInScope.has(source.sourceId));
    return {
      text,
      html: wantHtml ? `<!doctype html>\n<html><head><meta charset="utf-8"><title>${escapeHtml(title ?? 'Word document')}</title></head><body>\n${markup}\n</body></html>\n` : '',
      markdown, raw,
      references: uri ? storedReferences(ctx, referenceRanges(ctx, flow.spans), uri) : initialReferences,
      alerts: uri ? storedAlerts(ctx, flow.spans) : initialAlerts,
      sourceMap: map,
    };
  };
  return { raw, references: initialReferences, alerts: initialAlerts, render };
}

export function exportWordPortable(graph: WordGraph, route: string, options: WordProjectionOptions, format: 'all' | 'text' | 'html' | 'markdown' = 'all'): WordPortableProjection | null {
  return prepareWordPortableExport(graph, route, options)?.render(format) ?? null;
}
