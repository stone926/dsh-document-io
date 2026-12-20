import { renderDocDiagram, type DiagramRequest } from './doc/doc-drawing-render.js';
import { readerMemoryBytes } from './reader-thread.js';
import { createHash } from 'node:crypto';
import { readFile, stat } from 'node:fs/promises';
import { basename, dirname } from 'node:path';
import { parentPort } from 'node:worker_threads';
import { DocumentError } from './errors.js';
import { readArtifact } from './cache.js';
import { addressedDigestName } from './addressed-files.js';
import { writeWordBody } from './word/word-body-output.js';
import { writeWordEvidence } from './word/word-evidence-output.js';
import { ownBytes, receivedBytes } from './thread-bytes.js';
import { writeWordBuild } from './word/word-build-output.js';
import { decodeWordGraphStore, WORD_GRAPH_SUFFIX } from './word/word-graph-store.js';
import { buildWordGraph } from './word/word-graph-build.js';
import type { WordBuildLimits } from './word/word-graph-build.js';
import { WordPackage } from './word/word-package.js';
import { rasterWordPreview } from './word/word-preview.js';
import type { WordBodyRequest, WordBuildRequest, WordBuildResult, WordBuiltGraph, WordEvidenceRequest, WordEvidenceResult, WordStoredFile, WordPreviewRequest, WordXmlTarget } from './word/word-reader-types.js';
import { readSourceXml } from './word/word-source-xml.js';
import { withSharpOperation } from './image/sharp-runtime.js';
import { decodeStoredText } from './stored-text.js';
import { withRecoveryMode, type RecoveryMode } from './recovery-policy.js';

export interface WordWorkerConfig {
  limits: WordBuildLimits;
  maxImageBytes: number;
  metafileRenderer: boolean;
}

export type WordTask =
  | { op: 'diagram'; request: DiagramRequest }
  | { op: 'build'; request: WordBuildRequest }
  | { op: 'body'; request: WordBodyRequest }
  | { op: 'evidence'; request: WordEvidenceRequest }
  | { op: 'preview'; request: WordPreviewRequest }
  | { op: 'parts'; package: WordStoredFile; names: string[] }
  | { op: 'sourceXml'; package: WordStoredFile; targets: WordXmlTarget[] };

export interface WireError { code: string; message: string; details: Record<string, unknown> }
export type WordWorkerInput = { task: WordTask; config: WordWorkerConfig; recoveryMode: RecoveryMode };
export type WordWorkerOutput = { graphReady: WordBuiltGraph } | { result: unknown; usedBytes: number } | { error: WireError };

const port = parentPort!;
async function fileBytes(file: string, maxBytes: number, subject: string): Promise<Buffer> {
  if ((await stat(file)).size > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', `${subject} exceeds its byte limit.`, { stage: 'parse' });
  return readFile(file);
}

async function storedBytes(stored: WordStoredFile, maxBytes: number, subject: string, text = false): Promise<Buffer> {
  const physical = await fileBytes(stored.file, maxBytes, subject);
  const bytes = text ? await decodeStoredText(physical, maxBytes) : physical;
  if (createHash('sha256').update(bytes).digest('hex') !== stored.sha256) {
    throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', `${subject} failed its content digest check.`);
  }
  return bytes;
}

let lastPackage: (WordStoredFile & { bytes: Buffer }) | undefined;

async function openPackage(stored: WordStoredFile, config: WordWorkerConfig): Promise<WordPackage> {
  if (lastPackage?.file !== stored.file || lastPackage.sha256 !== stored.sha256) {
    lastPackage = undefined;
    lastPackage = { ...stored, bytes: await storedBytes(stored, config.limits.maxInputBytes, 'Stored Word package') };
  }
  return WordPackage.open(lastPackage.bytes, config.limits);
}

async function build(request: WordBuildRequest, config: WordWorkerConfig): Promise<WordBuildResult> {
  const { limits } = config;
  const bytes = await fileBytes(request.source, limits.maxInputBytes, 'Word document');
  const original = request.original && {
    legacy: JSON.parse((await storedBytes(request.original.legacy, limits.maxArtifactBytes, 'Original document inventory', true)).toString('utf8')) as Record<string, unknown>,
    ...(request.original.preparation && { preparation: request.original.preparation }),
  };
  const graph = await buildWordGraph(bytes, { origin: request.origin, limits, metafileRenderer: config.metafileRenderer,
    ...(original && { original }) });
  const result = writeWordBuild(graph, request, limits.maxArtifactBytes);
  if (request.evidence) {
    port.postMessage({ graphReady: result } satisfies WordWorkerOutput);
    result.evidence = await writeWordEvidence(graph, addressedDigestName(result.graph.sha256, WORD_GRAPH_SUFFIX), request.evidence,
      request.reading, request.outputDir, limits.maxArtifactBytes);
    result.metadataKnownLoss ??= result.evidence.knownLoss;
  }
  return result;
}

async function evidence({ graph: stored, sourceHash, route, reading, outputDir }: WordEvidenceRequest, config: WordWorkerConfig): Promise<WordEvidenceResult> {
  const maxBytes = config.limits.maxArtifactBytes;
  const bytes = await readArtifact(dirname(stored.file), basename(stored.file), maxBytes);
  const mismatch = () => new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored Word graph failed its source identity check.');
  if (createHash('sha256').update(bytes).digest('hex') !== stored.sha256) throw mismatch();
  const graph = decodeWordGraphStore(bytes);
  if ((reading.format === 'doc' ? graph.source?.originalSha256 : graph.source?.sha256) !== sourceHash) throw mismatch();
  return writeWordEvidence(graph, addressedDigestName(stored.sha256, WORD_GRAPH_SUFFIX), route, reading, outputDir, maxBytes);
}

async function preview(request: WordPreviewRequest, config: WordWorkerConfig): Promise<Uint8Array> {
  if (request.backend === 'windows-gdiplus') throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Windows metafile preview requires the host renderer.', { stage: 'render' });
  const source = request.image;
  const image = 'bytes' in source ? receivedBytes(source.bytes) : (await openPackage(source.package, config)).bytesSync(source.part);
  if (!image) {
    throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The saved image differs from the one its source graph records.', { stage: 'render' });
  }
  return rasterWordPreview(image, { ...request, backend: request.backend ?? 'sharp',
    maxImagePixels: config.limits.maxImagePixels, maxImageDimension: config.limits.maxImageDimension, maxImageBytes: config.maxImageBytes });
}

async function parts(stored: WordStoredFile, names: readonly string[], config: WordWorkerConfig): Promise<(Uint8Array | null)[]> {
  const pkg = await openPackage(stored, config), found: (Uint8Array | null)[] = [];
  let total = 0;
  for (const name of names) {
    let bytes: Buffer | undefined;
    try { if (pkg.partMap.has(name)) bytes = pkg.bytesSync(name); }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error;
    }
    total += bytes?.length ?? 0;
    if (total > config.limits.maxArtifactBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Requested package parts exceed their byte budget.', { stage: 'export' });
    found.push(bytes ? ownBytes(bytes) : null);
  }
  return found;
}

async function sourceXml(stored: WordStoredFile, targets: readonly WordXmlTarget[], config: WordWorkerConfig): Promise<(string | null)[]> {
  const found = await readSourceXml(await openPackage(stored, config), targets, config.limits.maxArtifactBytes);
  return targets.map(target => found.get(target) ?? null);
}

async function run(task: WordTask, config: WordWorkerConfig): Promise<{ result: unknown; transfer: ArrayBuffer[] }> {
  if (task.op === 'body') {
    const { source } = task.request;
    const bytes = await readArtifact(dirname(source.file), basename(source.file), config.limits.maxInputBytes);
    if (createHash('sha256').update(bytes).digest('hex') !== source.sha256) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored Word package failed its content digest check.');
    }
    const pkg = await WordPackage.open(bytes, config.limits);
    return { result: await writeWordBody(pkg, task.request, { sourceSha256: source.sha256, limits: config.limits,
      metafileRenderer: config.metafileRenderer }), transfer: [] };
  }
  if (task.op === 'build') return { result: await build(task.request, config), transfer: [] };
  if (task.op === 'evidence') return { result: await evidence(task.request, config), transfer: [] };
  if (task.op === 'diagram') {
    const png = ownBytes(await renderDocDiagram(task.request, config.limits.maxImagePixels, config.maxImageBytes));
    return { result: png, transfer: [png.buffer] };
  }
  if (task.op === 'preview') {
    const png = ownBytes(await preview(task.request, config));
    return { result: png, transfer: [png.buffer] };
  }
  if (task.op === 'parts') {
    const found = await parts(task.package, task.names, config);
    return { result: found, transfer: found.flatMap(bytes => bytes ? [bytes.buffer as ArrayBuffer] : []) };
  }
  return { result: await sourceXml(task.package, task.targets, config), transfer: [] };
}

port.on('message', (input: WordWorkerInput) => {
  withRecoveryMode(input.recoveryMode ?? 'strict', () => withSharpOperation(() => run(input.task, input.config))).then(({ result, transfer }) => {
    port.postMessage({ result, usedBytes: readerMemoryBytes() } satisfies WordWorkerOutput, transfer);
  }, (error: unknown) => {
    const failure = error instanceof DocumentError ? error
      : new DocumentError('DOCUMENT_OPERATION_FAILED', 'Word document processing failed.', { stage: 'parse', backend: 'node-word' });
    port.postMessage({ error: { code: failure.code, message: failure.message,
      details: { ...failure.details, stage: failure.stage, retryable: failure.retryable } } } satisfies WordWorkerOutput);
  });
});
