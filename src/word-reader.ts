import { createHash } from 'node:crypto';
import { readFile, readdir } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Worker } from 'node:worker_threads';
import { DEFAULT_CONFIG, resolveWorkerHeapMb } from './config.js';
import { DocumentError, aborted, abortError } from './errors.js';
import { ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE } from './font-pua.js';
import { NodeDocumentJobs } from './node-document-jobs.js';
import { windowsMetafileBackend } from './office-gdiplus.js';
import { crossPlatformMetafileBackend } from './office-metafile-svg.js';
import { sharpInstallationIdentity } from './sharp-installation.js';
import { SYMBOL_MAPS_FILE } from './symbol-maps.js';
import type { DocumentConfig } from './service-types.js';
import { ownBytes, receivedBytes } from './thread-bytes.js';
import { isPngOf } from './word-preview.js';
import type { WordBodyRequest, WordBodyResult, WordBuildRequest, WordBuildResult, WordBuiltFile, WordBuiltGraph, WordEvidenceRequest, WordEvidenceResult, WordStoredFile, WordPreviewRequest, WordReaderClient, WordXmlTarget } from './word-reader-types.js';
import type { WordTask, WordWorkerConfig, WordWorkerInput, WordWorkerOutput } from './word-worker.js';
import { currentRecoveryMode, RECOVERY_POLICY_VERSION } from './recovery-policy.js';

const workerUrl = new URL('./word-worker.js', import.meta.url);

async function implementationDigest(): Promise<string> {
  const hash = createHash('sha256');
  const add = async (directory: string, names: string[]) => {
    for (const name of names.sort()) hash.update(`${name}\0`).update(await readFile(join(directory, name)));
  };
  const modules = fileURLToPath(new URL('./', workerUrl));
  await add(modules, (await readdir(modules)).filter(name => /^(word-.*|doc-.*|font-.*|ooxml-.*|mermaid-projection|embedded-(?:office-artifacts|document-payload)|legacy-.*|pptx-ole-native|pptx-package|pptx-xml|office-worker|office-math-.*|cfb-.*|office-image-.*|office-static-.*|office-bitmap|office-gdiplus|office-gdi-fonts|office-metafile(?:-[^/]+)?|(?:original|gif|jpeg|png|webp)-image|image-(?:delivery|exif)|sharp-(installation|runtime)|package-identity|png-animation|xlsx-.*|zip-inflate|xml-feed|opc-paths|symbol-maps|value-interner)\.js$/.test(name)));
  for (const asset of [SYMBOL_MAPS_FILE, ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE]) hash.update(await readFile(asset));
  return hash.digest('hex');
}

export function wordWorkerConfig(config: DocumentConfig): WordWorkerConfig {
  return {
    limits: {
      maxInputBytes: config.maxInputBytes, maxArtifactBytes: config.maxArtifactBytes, maxXmlBytes: config.maxXmlBytes,
      maxXmlDepth: config.maxXmlDepth, maxArchiveEntries: config.maxArchiveEntries ?? DEFAULT_CONFIG.maxArchiveEntries,
      maxUncompressedBytes: config.maxUncompressedBytes ?? DEFAULT_CONFIG.maxUncompressedBytes,
      maxXmlNodes: config.maxXmlNodes ?? DEFAULT_CONFIG.maxXmlNodes, maxXmlTextChars: config.maxXmlTextChars ?? DEFAULT_CONFIG.maxXmlTextChars,
      maxImagePixels: config.maxImagePixels, maxImageDimension: config.maxImageDimension ?? DEFAULT_CONFIG.maxImageDimension,
      maxWordObjects: config.maxWordObjects ?? DEFAULT_CONFIG.maxWordObjects,
      maxChartCells: config.maxChartCells ?? DEFAULT_CONFIG.maxChartCells,
      maxChartFallbackBytes: config.maxChartFallbackBytes ?? DEFAULT_CONFIG.maxChartFallbackBytes,
      maxDiagramNodes: config.maxDiagramNodes ?? DEFAULT_CONFIG.maxDiagramNodes,
      maxDiagramConnections: config.maxDiagramConnections ?? DEFAULT_CONFIG.maxDiagramConnections,
      maxDiagramDepth: config.maxDiagramDepth ?? DEFAULT_CONFIG.maxDiagramDepth,
      mermaidMaxNodes: config.mermaidMaxNodes ?? DEFAULT_CONFIG.mermaidMaxNodes,
      mermaidMaxEdges: config.mermaidMaxEdges ?? DEFAULT_CONFIG.mermaidMaxEdges,
      mermaidMaxNodeChars: config.mermaidMaxNodeChars ?? DEFAULT_CONFIG.mermaidMaxNodeChars,
      maxAltChunkBytes: config.maxAltChunkBytes ?? DEFAULT_CONFIG.maxAltChunkBytes,
    },
    maxImageBytes: config.maxImageBytes,
    metafileRenderer: true,
  };
}

function protocol(): never {
  throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word reader result.');
}

function builtFile(value: unknown): WordBuiltFile {
  const file = value as WordBuiltFile | undefined;
  if (!file || typeof file.file !== 'string' || !Number.isSafeInteger(file.bytes) || typeof file.sha256 !== 'string' || !/^[0-9a-f]{64}$/.test(file.sha256)) protocol();
  return file;
}
function builtEvidence(value: unknown): WordEvidenceResult {
  const evidence = value as WordEvidenceResult | undefined;
  if (!evidence || !Array.isArray(evidence.chunks) || typeof evidence.knownLoss !== 'boolean') protocol();
  return { manifest: builtFile(evidence.manifest), chunks: evidence.chunks.map(builtFile), knownLoss: evidence.knownLoss };
}

function builtGraph(value: unknown): WordBuiltGraph {
  const result = value as WordBuiltGraph | undefined;
  if (!result || typeof result.sourceSha256 !== 'string') protocol();
  return { sourceSha256: result.sourceSha256, graph: builtFile(result.graph),
    ...(typeof result.originalSha256 === 'string' && { originalSha256: result.originalSha256 }),
    ...(typeof result.metadataKnownLoss === 'boolean' && { metadataKnownLoss: result.metadataKnownLoss }),
    ...(result.reading && { reading: builtFile(result.reading) }),
    ...(result.index && { index: builtFile(result.index) }) };
}

export class WordReader implements WordReaderClient {
  private implementation?: Promise<string>;
  private live?: Worker;
  private idle?: NodeJS.Timeout;
  private stopping?: Promise<void>;
  private readonly controller = new AbortController();
  private readonly jobs: NodeDocumentJobs;
  private readonly settings: WordWorkerConfig;

  constructor(private readonly config: DocumentConfig, private readonly releaseIdlePdf?: () => Promise<void>) {
    this.jobs = new NodeDocumentJobs(config.maxQueuedJobs);
    this.settings = wordWorkerConfig(config);
  }

  async fingerprint(signal?: AbortSignal): Promise<string> {
    aborted(signal);
    const recoveryMode = currentRecoveryMode(this.config.recoveryMode);
    const [implementation, sharp] = await Promise.all([
      this.implementation ??= implementationDigest().catch(error => { this.implementation = undefined; throw error; }),
      sharpInstallationIdentity(),
    ]);
    aborted(signal);
    return createHash('sha256').update(JSON.stringify({ implementation, unicode: process.versions.unicode, recoveryMode, recoveryPolicyVersion: RECOVERY_POLICY_VERSION,
      settings: this.settings, sharp, windowsMetafile: windowsMetafileBackend ?? null, crossPlatformMetafile: crossPlatformMetafileBackend })).digest('hex');
  }

  async build(request: WordBuildRequest, signal?: AbortSignal): Promise<WordBuildResult> {
    let completed: WordBuiltGraph | undefined;
    const graphReady = request.evidence ? (value: WordBuiltGraph) => { completed = builtGraph(value); } : undefined;
    try {
      const result = await this.run({ op: 'build', request }, signal, [], graphReady) as WordBuildResult;
      const graph = builtGraph(result);
      return { ...graph, ...(result.evidence && { evidence: builtEvidence(result.evidence) }) };
    } catch (error) {
      if (error instanceof DocumentError && error.code === 'DOCUMENT_PROCESS_CLEANUP_FAILED') throw error;
      aborted(signal);
      aborted(this.controller.signal);
      if (!completed || !(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error;
      return { ...completed, evidenceError: new DocumentError(error.code, error.message,
        { ...error.details, stage: 'evidence', retryable: error.retryable }) };
    }
  }

  async body(request: WordBodyRequest, signal?: AbortSignal): Promise<WordBodyResult | undefined> {
    const result = await this.run({ op: 'body', request }, signal) as WordBodyResult | null;
    if (result === null) return undefined;
    if (!result || !Array.isArray(result.chunks)) protocol();
    return { manifest: builtFile(result.manifest), chunks: result.chunks.map(builtFile) };
  }

  async evidence(request: WordEvidenceRequest, signal?: AbortSignal): Promise<WordEvidenceResult> {
    return builtEvidence(await this.run({ op: 'evidence', request }, signal));
  }

  async preview(request: WordPreviewRequest, signal?: AbortSignal): Promise<Buffer> {
    const transfer: ArrayBuffer[] = [];
    let image = request.image;
    if ('bytes' in image) {
      const bytes = ownBytes(image.bytes);
      image = { bytes };
      transfer.push(bytes.buffer);
    }
    const png = receivedBytes(await this.run({ op: 'preview', request: { ...request, image } }, signal, transfer));
    if (!png || !isPngOf(png, request.width, request.height)) protocol();
    return png;
  }

  async parts(source: WordStoredFile, names: readonly string[], signal?: AbortSignal): Promise<(Buffer | undefined)[]> {
    const found = await this.run({ op: 'parts', package: source, names: [...names] }, signal);
    if (!Array.isArray(found) || found.length !== names.length) protocol();
    return found.map(bytes => receivedBytes(bytes));
  }

  async sourceXml(source: WordStoredFile, targets: readonly WordXmlTarget[], signal?: AbortSignal): Promise<(string | undefined)[]> {
    const found = await this.run({ op: 'sourceXml', package: source,
      targets: targets.map(({ locator, attributes }) => ({ locator, attributes: { sourceXmlKind: attributes.sourceXmlKind, sourceSpan: attributes.sourceSpan } })) }, signal);
    if (!Array.isArray(found) || found.length !== targets.length) protocol();
    return found.map(xml => typeof xml === 'string' ? xml : undefined);
  }

  private run(task: WordTask, caller: AbortSignal | undefined, transfer: ArrayBuffer[] = [],
    graphReady?: (graph: WordBuiltGraph) => void): Promise<unknown> {
    const signal = caller ? AbortSignal.any([caller, this.controller.signal]) : this.controller.signal;
    aborted(signal);
    const recoveryMode = task.op === 'preview' ? 'strict' : currentRecoveryMode(this.config.recoveryMode);
    return this.jobs.run(async () => {
      aborted(signal);
      if (this.releaseIdlePdf) {
        await this.releaseIdlePdf();
        aborted(signal);
      }
      clearTimeout(this.idle);
      await this.stopping;
      aborted(signal);
      const worker = this.live ?? new Worker(workerUrl, { execArgv: [], resourceLimits: {
        maxOldGenerationSizeMb: resolveWorkerHeapMb(this.config, 'word'), maxYoungGenerationSizeMb: 48, stackSizeMb: 4,
      } });
      if (!this.live) {
        this.live = worker;
        worker.on('error', () => { if (this.live === worker) this.live = undefined; });
        worker.once('exit', () => { if (this.live === worker) this.live = undefined; });
      }
      worker.ref();
      let reusable = false;
      try {
        return await new Promise<unknown>((resolve, reject) => {
          const post = (input: WordWorkerInput, list: ArrayBuffer[] = []) => {
            if (!settled) try { worker.postMessage(input, list); } catch { exited(); }
          };
          const cancel = () => finish(abortError());
          const deadline = setTimeout(() => finish(new DocumentError('DOCUMENT_TIMEOUT', 'Word document processing exceeded its deadline.',
            { stage: task.op, retryable: true })), this.config.parseTimeoutMs);
          const failed = (error: Error & { code?: string }) => {
            const exhausted = error.code === 'ERR_WORKER_OUT_OF_MEMORY';
            finish(new DocumentError(exhausted ? 'DOCUMENT_TOO_LARGE' : 'DOCUMENT_OPERATION_FAILED',
              exhausted ? 'Word document exceeds the reader memory limit.' : 'Word reader failed.', { stage: task.op }));
          };
          const exited = () => finish(new DocumentError('DOCUMENT_OPERATION_FAILED', 'Word reader exited before returning its result.', { stage: task.op }));
          let reportedGraph = false;
          const message = (reply: WordWorkerOutput) => {
            if ('graphReady' in reply) {
              try {
                if (!graphReady || reportedGraph) protocol();
                graphReady(reply.graphReady);
                reportedGraph = true;
              } catch (error) {
                finish(error instanceof DocumentError ? error : new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word graph progress.'));
              }
            } else if ('error' in reply) finish(new DocumentError(reply.error.code, reply.error.message, reply.error.details));
            else if ('result' in reply) {
              reusable = reply.reusable === true;
              finish(undefined, reply.result);
            } else finish(new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid Word reader result.'));
          };
          let settled = false;
          function finish(error?: Error, value?: unknown) {
            if (settled) return;
            settled = true;
            clearTimeout(deadline);
            signal.removeEventListener('abort', cancel);
            worker.off('error', failed).off('exit', exited).off('message', message);
            if (error) reject(error); else resolve(value);
          }
          worker.once('error', failed).once('exit', exited).on('message', message);
          signal.addEventListener('abort', cancel, { once: true });
          if (signal.aborted) cancel();
          else post({ task, config: this.settings, recoveryMode }, transfer);
        });
      } finally {
        if (reusable && !signal.aborted && this.live === worker) {
          this.idle = setTimeout(() => { void this.retire(worker); }, 2000);
          this.idle.unref();
          worker.unref();
        } else await this.retire(worker);
      }
    }, signal);
  }

  private retire(worker: Worker): Promise<void> {
    if (this.live === worker) this.live = undefined;
    this.stopping = worker.terminate().then(() => {});
    return this.stopping;
  }

  async dispose(): Promise<void> {
    this.controller.abort();
    clearTimeout(this.idle);
    if (this.live) await this.retire(this.live);
    else await this.stopping;
  }
}
