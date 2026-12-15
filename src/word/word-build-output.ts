import { join } from 'node:path';
import { addressedDigestName } from '../addressed-files.js';
import { DocumentError } from '../errors.js';
import { resourceUri } from '../resource-uri.js';
import { WORD_GRAPH_SUFFIX, writeWordGraphStore } from './word-graph-store.js';
import { projectWordReading, projectWordIndex, wordMetadataKnownLoss } from './word-projector.js';
import { LARGE_WORD_PART_BYTES, type WordPart } from './word-package.js';
import type { WordBuildRequest, WordBuildResult, WordBuiltFile, WordReadingRequest } from './word-reader-types.js';
import { addWordSourceAlerts, storedWordView, writeStoredView } from './word-reading-view.js';
import type { TextResource } from '../resource-types.js';
import type { WordGraph, WordProjectionOptions } from './word-types.js';

const GRAPH_FILE = 'word-graph.jsonl';
const READING_FILE = 'reading.json';
const INDEX_FILE = 'index.json';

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
  const options = wordReadingOptions(request.reading);
  const format = request.reading.format;
  const graphDigestName = addressedDigestName(stored.sha256, WORD_GRAPH_SUFFIX);

  if (!hasEmbeddedDocuments && !request.evidence && (deferred || request.skipReading)) {
    try {
      const projectedIndex = projectWordIndex(graph, options, request.headinglessLines);
      if (projectedIndex && projectedIndex.type === 'text') {
        const indexRes = projectedIndex as TextResource;
        addWordSourceAlerts(indexRes, graph, format, 'index.txt', options.uri);
        const indexView = storedWordView(indexRes, graph, format, graphDigestName);
        result.index = { file: INDEX_FILE, ...writeStoredView(indexView, join(request.outputDir, INDEX_FILE), maxArtifactBytes) };
      }
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE') throw error;
    }
  }

  if (request.skipReading || deferred || hasEmbeddedDocuments) {
    if (!request.evidence) result.metadataKnownLoss = wordMetadataKnownLoss(graph, options);
    return result;
  }
  let reading: WordBuiltFile | undefined;
  try {
    const projected = projectWordReading(graph, options, knownLoss => { result.metadataKnownLoss = knownLoss; });
    addWordSourceAlerts(projected, graph, format, 'reading.txt', options.uri);
    const view = storedWordView(projected, graph, format, graphDigestName, projected.coverage);
    reading = { file: READING_FILE, ...writeStoredView(view, join(request.outputDir, READING_FILE), maxArtifactBytes) };
  } catch (error) {
    if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE') throw error;
  }
  if (reading) result.reading = reading;
  return result;
}
