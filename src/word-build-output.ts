import { join } from 'node:path';
import { addressedDigestName } from './addressed-files.js';
import { DocumentError } from './errors.js';
import { resourceUri } from './resource-uri.js';
import { WORD_GRAPH_SUFFIX, writeWordGraphStore } from './word-graph-store.js';
import { projectWordReading, wordMetadataKnownLoss } from './word-projector.js';
import { LARGE_WORD_PART_BYTES, type WordPart } from './word-package.js';
import type { WordBuildRequest, WordBuildResult, WordBuiltFile, WordReadingRequest } from './word-reader-types.js';
import { addWordSourceAlerts, storedWordView, writeStoredView } from './word-reading-view.js';
import type { WordGraph, WordProjectionOptions } from './word-types.js';

const GRAPH_FILE = 'word-graph.jsonl';
const READING_FILE = 'reading.json';

export function wordReadingOptions(request: WordReadingRequest): WordProjectionOptions {
  return { ...request.limits, uri: route => resourceUri(request.alias, route) };
}

export function writeWordBuild(graph: WordGraph, request: WordBuildRequest, maxArtifactBytes: number): WordBuildResult {
  if (request.normalization) graph.normalization = request.normalization;
  const stored = writeWordGraphStore(graph, join(request.outputDir, GRAPH_FILE), maxArtifactBytes);
  const result: WordBuildResult = { sourceSha256: String(graph.source?.sha256), graph: { file: GRAPH_FILE, ...stored } };
  if (typeof graph.source?.originalSha256 === 'string') result.originalSha256 = graph.source.originalSha256;
  const parts = (graph.inventory as { parts?: WordPart[] } | undefined)?.parts;
  const deferred = request.deferLargeBody && Array.isArray(parts)
    && parts.some(part => part.name === graph.source?.mainPart && part.bytes >= LARGE_WORD_PART_BYTES);
  const hasEmbeddedDocuments = graph.objects.some(object => object.attributes.embeddedDocument !== undefined);
  if (request.skipReading || deferred || hasEmbeddedDocuments) {
    if (!request.evidence) result.metadataKnownLoss = wordMetadataKnownLoss(graph, wordReadingOptions(request.reading));
    return result;
  }
  let reading: WordBuiltFile | undefined;
  try {
    const options = wordReadingOptions(request.reading), format = request.reading.format;
    const projected = projectWordReading(graph, options, knownLoss => { result.metadataKnownLoss = knownLoss; });
    addWordSourceAlerts(projected, graph, format, 'reading.txt', options.uri);
    const view = storedWordView(projected, graph, format, addressedDigestName(stored.sha256, WORD_GRAPH_SUFFIX), projected.coverage);
    reading = { file: READING_FILE, ...writeStoredView(view, join(request.outputDir, READING_FILE), maxArtifactBytes) };
  } catch (error) {
    if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE') throw error;
  }
  if (reading) result.reading = reading;
  return result;
}
