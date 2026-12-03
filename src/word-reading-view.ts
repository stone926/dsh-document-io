import { writeDigestFile } from './digest-file.js';
import { DocumentError } from './errors.js';
import type { TextResource } from './resource-types.js';
import type { WordGraph } from './word-types.js';
import { wordAccounting } from './word-export.js';
import { omitWordSoftHyphens } from './word-projection-core.js';
import type { LegacyFieldInventory } from './word-legacy-fields.js';

export interface WordReadSummary {
  graphArtifact: string;
  sourceHash: string;
  accounting: ReturnType<typeof wordAccounting>;
  hasOriginalFields: boolean;
}
export type StoredWordResource = TextResource & { wordReadSummary?: WordReadSummary };

export function isBodyReading(route: string): boolean {
  return route === 'reading.txt' || route === 'body/reading.txt';
}

export function isStoredWordLeaf(route: string): boolean {
  return /(?:reading|latex|candidate|grid)\.txt$/.test(route);
}

export function hasOriginalFieldEquations(graph: WordGraph): boolean {
  const fields = (graph.legacy as { fieldEvidence?: LegacyFieldInventory } | undefined)?.fieldEvidence;
  return !!fields?.entries.some(field => typeof field.equation?.text === 'string' && field.equation.text);
}

export function wordReadingHasText(graph: WordGraph): boolean {
  return graph.representations.some(rep => typeof rep.text === 'string' && !!omitWordSoftHyphens(rep.text).trim()
    && rep.role !== 'candidate' && rep.admission === 'accepted');
}

export function wordReadingHasObjects(graph: WordGraph): boolean {
  return graph.objects.some(object => object.kind === 'picture' || object.kind === 'object' || object.kind === 'ole');
}

export function wordImageOnlyAlert(uri: (route: string) => string): TextResource['alerts'][number] {
  return { code: 'WORD_IMAGE_ONLY_TEXT', severity: 'warning', impact: 'blocking',
    message: `No usable source text was extracted. This reading consists of image/object markers. Read ${uri('layout/index.txt')} for page images and the derived text layer.` };
}

export function addWordSourceAlerts(resource: TextResource, graph: WordGraph, format: string, route: string,
  uri: (route: string) => string): void {
  if (isBodyReading(route) && !wordReadingHasText(graph) && wordReadingHasObjects(graph)) resource.alerts.unshift(wordImageOnlyAlert(uri));
  if (format === 'doc') {
    const bound = (graph.originalFieldBindings as { bindings?: unknown[] } | undefined)?.bindings?.length;
    const fallback = (graph.normalization as { fallback?: string } | undefined)?.fallback === 'original-binary-static';
    resource.alerts.unshift(fallback
      ? { code: 'WORD_BINARY_FALLBACK', severity: 'warning', impact: 'degraded',
        message: 'Normalization failed; reading uses original DOC text pieces and admitted source-bound fields. Layout, ordinary-text formatting and unmapped inline objects remain unresolved. See normalization/report.json.' }
      : { code: 'WORD_NORMALIZED_SOURCE', severity: 'warning', impact: 'none', ...(bound ? { params: { boundFields: bound } } : {}),
        message: bound
          ? `Reading uses normalized DOCX with ${bound} original field equations bound by source-position bookmarks. Other original/normalized correspondence and overall fidelity remain unverified. See normalization/report.json.`
          : 'Reading derives from normalized DOCX. Original DOC storage inventory is partial; live use and object correspondence remain unknown. See normalization/report.json.' });
  }
  for (const message of (graph.legacy as { warnings?: string[] } | undefined)?.warnings ?? []) {
    resource.alerts.push({ code: 'WORD_CONTAINER_RECOVERED', severity: 'warning', impact: 'none', message });
  }
}

export function storedWordView(resource: TextResource, graph: WordGraph, format: string, graphArtifact: string | undefined,
  coverage?: Parameters<typeof wordAccounting>[1]): StoredWordResource {
  const { raw: _raw, ...view } = resource as StoredWordResource;
  if (graphArtifact) {
    view.wordReadSummary = { graphArtifact,
      sourceHash: String(format === 'doc' ? graph.source?.originalSha256 : graph.source?.sha256),
      accounting: wordAccounting(graph, coverage), hasOriginalFields: hasOriginalFieldEquations(graph) };
  }
  return view;
}

const VIEW_SLICE = 8192;

function* storedViewText(view: StoredWordResource): Generator<string> {
  let separator = '{';
  for (const [key, value] of Object.entries(view)) {
    if (Array.isArray(value) && value.length > VIEW_SLICE) {
      yield `${separator}${JSON.stringify(key)}:`;
      for (let start = 0; start < value.length; start += VIEW_SLICE) {
        yield (start ? ',' : '[') + JSON.stringify(value.slice(start, start + VIEW_SLICE)).slice(1, -1);
      }
      yield ']';
    } else {
      const text = JSON.stringify(value) as string | undefined;
      if (text === undefined) continue;
      yield `${separator}${JSON.stringify(key)}:${text}`;
    }
    separator = ',';
  }
  yield separator === '{' ? '{}' : '}';
}

function viewTooLarge(): never {
  throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word reading exceeds its artifact budget.', { stage: 'project-word' });
}

export function storedViewBytes(view: StoredWordResource, maxBytes: number): Buffer {
  const chunks: Buffer[] = [];
  let bytes = 0;
  for (const text of storedViewText(view)) {
    const data = Buffer.from(text);
    bytes += data.length;
    if (bytes > maxBytes) viewTooLarge();
    chunks.push(data);
  }
  return Buffer.concat(chunks, bytes);
}

export function writeStoredView(view: StoredWordResource, file: string, maxBytes: number): { bytes: number; sha256: string } {
  return writeDigestFile(file, maxBytes, viewTooLarge, output => {
    for (const text of storedViewText(view)) output.write(text);
  });
}
