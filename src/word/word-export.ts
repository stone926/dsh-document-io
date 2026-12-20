import { externalReadingStory } from './word-story-reading.js';
import { mediaPath } from '../image/media-containers.js';
import { excluded, wordHiddenSummary } from './word-projection-core.js';
import type { WordGraph, WordPortableProjection, WordSourceMap } from './word-types.js';
import type { ExportFile } from '../resource-types.js';
import { hash, jsonBytes } from '../resource-registry.js';
import { projectWordCoverage } from './word-projector.js';
import type { WordCoverage } from './word-projector.js';

export function wordOriginalFieldBindings(graph: WordGraph, scope: string) {
  const pick = (value: unknown, keys: string[]) => {
    const record = value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {};
    return Object.fromEntries(keys.filter(key => record[key] !== undefined).map(key => [key, record[key]]));
  };
  const bindings = graph.objects.flatMap(object => {
    const proof = pick(object.attributes.normalizedFieldBinding, ['status', 'method', 'bookmarkName', 'bookmarkId', 'startNodePath', 'endNodePath',
      'originalSha256', 'preparedSha256', 'normalizedSha256', 'streamSha256', 'sourceKind', 'instructionSha256', 'pictureSha256', 'picLocation']);
    if (proof.status !== 'bound' || proof.method !== 'original-field-bookmark') return [];
    const originalField = pick(object.attributes.originalField, ['sourceId']);
    const binding = object.attributes.normalizedFieldBinding as Record<string, unknown>;
    return [{sourceId: object.sourceId, route: object.route, fieldSourceId: originalField.sourceId, ...proof,
      normalizedLocator: pick(binding.normalizedLocator, ['kind', 'origin', 'part', 'nodePath']),
      originalFieldLocator: pick(binding.originalFieldLocator, ['kind', 'stream', 'cpStart', 'cpEnd', 'beginCp', 'separatorCp', 'endCp', 'resultCpStart', 'resultCpEnd', 'sourceSha256'])}];
  });
  return bindings.length ? { scope, bindings,
    semanticFidelity: 'Source-position bookmark correspondence; content interpretation and overall document fidelity are not independently verified.'} : undefined;
}

export function compactWordEvidence(files: ExportFile[]) {
  const binary = new Map<string, string>();
  for (const file of files) if (file.encoding === 'binary') binary.set(hash(file.data), file.name);
  if (!binary.size) return;
  const visit = (value: unknown): unknown => {
    if (Array.isArray(value)) {
      let result: unknown[] | undefined;
      for (let index = 0; index < value.length; index++) {
        const item = value[index], next = visit(item);
        if (next !== item) {
          result ??= value.slice();
          result[index] = next;
        }
      }
      return result ?? value;
    }
    if (!value || typeof value !== 'object') return value;
    const record = value as Record<string, unknown>;
    if (record.encoding === 'base64' && typeof record.data === 'string' && typeof record.sha256 === 'string') {
      const payload = Buffer.from(record.data, 'base64');
      const relativePath = binary.get(record.sha256);
      if (relativePath && payload.length === record.bytes && hash(payload) === record.sha256 && payload.toString('base64') === record.data) {
        const { data, ...metadata } = record;
        for (const key of Object.keys(metadata)) metadata[key] = visit(metadata[key]);
        metadata.encoding = 'bundle-file';
        metadata.relativePath = relativePath;
        return metadata;
      }
    }
    let result: Record<string, unknown> | undefined;
    for (const key of Object.keys(record)) {
      const item = record[key], next = visit(item);
      if (next !== item) {
        result ??= { ...record };
        result[key] = next;
      }
    }
    return result ?? record;
  };
  for (const file of [...files]) if (file.name.endsWith('.json')) {
    const value: unknown = JSON.parse(file.data.toString('utf8'));
    const compacted = visit(value);
    if (compacted !== value) file.data = jsonBytes(compacted);
  }
}

export function compactWordSourceMap(map: WordSourceMap) {
  const sources = [...map.sources];
  const indices = new Map(sources.map((source, index) => [source.sourceId, index]));
  const bySource = new Map<number, {startLine:number;endLine:number;startChar?:number;endChar?:number;precision:string;generated?:boolean}[]>();
  for (const { sourceId, locator, route, ...span } of map.spans) {
    let source = indices.get(sourceId);
    if (source === undefined) {
      source = sources.length;
      sources.push({ sourceId, locator, route, disposition: 'unknown' });
      indices.set(sourceId, source);
    }
    const group = bySource.get(source) ?? [];
    group.push(span); bySource.set(source,group);
  }
  const spans: unknown[][] = [];
  for (const [source,group] of bySource) {
    group.sort((a,b)=>a.startLine-b.startLine || (a.startChar??0)-(b.startChar??0));
    let previous: (typeof group)[number] | undefined;
    const emit = () => {if(previous)spans.push([source,previous.startLine,previous.endLine,previous.startChar??null,previous.endChar??null,previous.precision,previous.generated??false]);};
    for (const span of group) {
      const same = previous && previous.precision===span.precision && !!previous.generated===!!span.generated;
      if (same && previous!.startLine===span.startLine && previous!.endLine===span.endLine && previous!.endChar!==undefined && span.startChar!==undefined && previous!.endChar>=span.startChar) previous!.endChar=Math.max(previous!.endChar,span.endChar??span.startChar);
      else if (same && previous!.precision==='block' && previous!.endLine+1>=span.startLine) previous!.endLine=Math.max(previous!.endLine,span.endLine);
      else {emit();previous={...span};}
    }
    emit();
  }
  return { projection: map.projection,
    characterUnit: map.characterUnit, sources, spanColumns:['source','startLine','endLine','startChar','endChar','precision','generated'], spans, generated: map.generated };
}

export function wordReadingJson(portable: WordPortableProjection, scope: string) {
  const map = portable.sourceMap;
  const objects = new Map(portable.raw.objects.map(object=>[object.sourceId,object]));
  const semantics = new Map(map.sources.map(source=>[source.sourceId,source.semantics]));
  const ranges = new Map<string, {startLine:number;endLine:number}>();
  for (const {sourceId,startLine,endLine} of map.spans) {
    let object = objects.get(sourceId);
    while (object) {
      const range = ranges.get(object.sourceId);
      ranges.set(object.sourceId,{startLine:Math.min(range?.startLine??startLine,startLine),endLine:Math.max(range?.endLine??endLine,endLine)});
      object = object.parentId ? objects.get(object.parentId) : undefined;
    }
  }
  const blockKinds = new Set(['paragraph', 'table', 'textbox', 'equation', 'picture', 'drawing', 'object', 'ole', 'unresolved']);
  const blocks = portable.raw.objects.filter(object => blockKinds.has(object.kind)).map(object => ({
    sourceId: object.sourceId, kind: object.kind, route: object.route,
    semantics: semantics.get(object.sourceId),
    lines: ranges.get(object.sourceId) ?? null,
  }));
  return { scope, text: portable.text, blocks,
    sourceMap: 'source-map.json', issues: 'issues.json', coverage: 'coverage.json',
    semantics: 'Source text and generated fallback markers; semantic fidelity is not independently verified.' };
}

export function wordAccounting(graph: WordGraph, coverage: WordCoverage = projectWordCoverage(graph, {uri: route => route})) {
  const external = coverage.textReadingBoundary.stories.filter(externalReadingStory);
  const dispositions = coverage.projectionDispositions;
  const count = (value: unknown) => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 ? value : null;
  const scope = graph.source?.origin === 'normalized' ? 'normalized DOCX source' : graph.source?.origin === 'original-binary' ? 'original DOC binary source' : 'document source';
  const hidden = wordHiddenSummary(graph.objects);
  return { scope, responsibilityCount: count(coverage.responsibilityCount), represented: count(dispositions?.represented ?? (dispositions ? 0 : null)),
    unresolved: count(dispositions?.unresolved ?? (dispositions ? 0 : null)), unexplainedPartCount: count(coverage.unexplainedPartCount),
    accountingBasis: coverage.accountingBasis, unexplainedPartCountBasis: coverage.unexplainedPartCountBasis,
    knownLossCount: coverage.knownLossCount, knownLossCountBasis: coverage.knownLossCountBasis, reportedKnownLossIssueCount: coverage.reportedKnownLossIssueCount,
    readingImpact: coverage.readingImpact, semanticQuality: coverage.semanticQuality,
    visualOnlyObjectCount: coverage.textReadingBoundary.visualOnlyObjectCount, savedPreviewAvailableCount: coverage.textReadingBoundary.savedPreviewAvailableCount,
    drawingsNotExtracted: coverage.textReadingBoundary.drawingsNotExtracted,
    externalStoryCount: external.length,
    externalStoryCharacterCount: coverage.textReadingBoundary.indexStoryCharacterCount,
    hiddenCount: hidden.count,
    ...(hidden.summary ? { hiddenSummary: hidden.summary } : {}),
    formCount: graph.objects.filter(o => o.kind === 'content-control' && !excluded(o)).length,
    commentCount: graph.stories.filter(story => story.kind === 'comment').length,
    mediaCount: graph.media?.length,
    ...(graph.media?.length === 1 && !graph.media[0]!.unavailable && { mediaEntry: mediaPath(graph.media[0]!, 1) }),
    issueCount: graph.issues.length, issueKinds: new Set(graph.issues.map(issue => issue.code)).size };
}
