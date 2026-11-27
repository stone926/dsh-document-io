import { createHash } from 'node:crypto';
import { mkdir, readFile, stat } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';
import { parentPort } from 'node:worker_threads';
import { DocumentError } from './errors.js';
import { readArtifact } from './cache.js';
import { addressedDigestName } from './addressed-files.js';
import { writeWordBody } from './word-body-output.js';
import { writeWordEvidence } from './word-evidence-output.js';
import { ownBytes, receivedBytes } from './thread-bytes.js';
import { writeWordBuild } from './word-build-output.js';
import { decodeWordGraphStore, WORD_GRAPH_SUFFIX } from './word-graph-store.js';
import { buildWordGraph } from './word-graph-build.js';
import type { WordBuildLimits } from './word-graph-build.js';
import { WordPackage } from './word-package.js';
import { rasterWordPreview } from './word-preview.js';
import type { WordBodyRequest, WordBuildRequest, WordBuildResult, WordBuiltGraph, WordEvidenceRequest, WordEvidenceResult, WordStoredFile, WordPreviewRequest, WordXmlTarget } from './word-reader-types.js';
import { readSourceXml } from './word-source-xml.js';

export interface WordWorkerConfig {
  limits: WordBuildLimits;
  maxImageBytes: number;
  metafileRenderer: boolean;
}

export type WordTask =
  | { op: 'build'; request: WordBuildRequest }
  | { op: 'body'; request: WordBodyRequest }
  | { op: 'evidence'; request: WordEvidenceRequest }
  | { op: 'preview'; request: WordPreviewRequest }
  | { op: 'parts'; package: WordStoredFile; names: string[] }
  | { op: 'sourceXml'; package: WordStoredFile; targets: WordXmlTarget[] };

export interface WireError { code: string; message: string; details: Record<string, unknown> }
export type WordWorkerInput = { task: WordTask; config: WordWorkerConfig } | { math: { result: string } | { error: WireError } };
export type WordWorkerOutput = { math: string } | { graphReady: WordBuiltGraph } | { result: unknown; reusable: boolean } | { error: WireError };

const port = parentPort!;
let mathAnswer: ((answer: { result: string } | { error: WireError }) => void) | undefined;

function convertMath(request: string): Promise<string> {
  return new Promise((resolve, reject) => {
    mathAnswer = answer => {
      mathAnswer = undefined;
      if ('result' in answer) resolve(answer.result);
      else reject(new DocumentError(answer.error.code, answer.error.message, answer.error.details));
    };
    port.postMessage({ math: request } satisfies WordWorkerOutput);
  });
}

async function fileBytes(file: string, maxBytes: number, subject: string): Promise<Buffer> {
  if ((await stat(file)).size > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', `${subject} exceeds its byte limit.`, { stage: 'parse' });
  return readFile(file);
}

async function storedBytes(stored: WordStoredFile, maxBytes: number, subject: string): Promise<Buffer> {
  const bytes = await fileBytes(stored.file, maxBytes, subject);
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
  const workDirectory = join(request.outputDir, 'math');
  await mkdir(workDirectory, { mode: 0o700 });
  const original = request.original && {
    legacy: JSON.parse((await storedBytes(request.original.legacy, limits.maxArtifactBytes, 'Original document inventory')).toString('utf8')) as Record<string, unknown>,
    ...(request.original.preparation && { preparation: request.original.preparation }),
  };
  const graph = await buildWordGraph(bytes, { origin: request.origin, limits, metafileRenderer: config.metafileRenderer,
    workDirectory, convertMath, ...(original && { original }) });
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
  const source = request.image;
  const image = 'bytes' in source ? receivedBytes(source.bytes) : (await openPackage(source.package, config)).bytesSync(source.part);
  if (!image || image.length !== request.bytes || createHash('sha256').update(image).digest('hex') !== request.sha256) {
    throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The saved image differs from the one its source graph records.', { stage: 'render' });
  }
  return rasterWordPreview(image, { width: request.width, height: request.height,
    maxImagePixels: config.limits.maxImagePixels, maxImageBytes: config.maxImageBytes });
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
    const { source, outputDir } = task.request;
    const bytes = await readArtifact(dirname(source.file), basename(source.file), config.limits.maxInputBytes);
    if (createHash('sha256').update(bytes).digest('hex') !== source.sha256) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Stored Word package failed its content digest check.');
    }
    const pkg = await WordPackage.open(bytes, config.limits);
    return { result: await writeWordBody(pkg, task.request, { sourceSha256: source.sha256, limits: config.limits,
      metafileRenderer: config.metafileRenderer, workDirectory: outputDir, convertMath }), transfer: [] };
  }
  if (task.op === 'build') return { result: await build(task.request, config), transfer: [] };
  if (task.op === 'evidence') return { result: await evidence(task.request, config), transfer: [] };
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
  if ('math' in input) {
    mathAnswer?.(input.math);
    return;
  }
  run(input.task, input.config).then(({ result, transfer }) => {
    port.postMessage({ result, reusable: process.memoryUsage().heapUsed < 64 * 1024 ** 2 } satisfies WordWorkerOutput, transfer);
  }, (error: unknown) => {
    const failure = error instanceof DocumentError ? error
      : new DocumentError('DOCUMENT_OPERATION_FAILED', 'Word document processing failed.', { stage: 'parse', backend: 'node-word' });
    port.postMessage({ error: { code: failure.code, message: failure.message,
      details: { ...failure.details, stage: failure.stage, retryable: failure.retryable } } } satisfies WordWorkerOutput);
  });
});
