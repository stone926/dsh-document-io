import { ReaderThread, type ReaderThreadClient } from '../reader-thread.js';
import type { EbookRequest } from '../ebook-worker.js';
import type { EbookWorkerFailure } from './ebook-worker-failure.js';
import { Worker } from 'node:worker_threads';
import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
import type { OverviewRequest } from '../image/overview.js';
import { inspectOriginalImage } from '../image/original-image.js';
import { createHash } from 'node:crypto';
import { readFile, mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { resolveWorkerHeapMb } from '../config.js';
import type { DocumentConfig } from '../service-types.js';
import type { WorkerResult } from '../worker-types.js';
import { aborted, abortError, DocumentError, memoryFailure } from '../errors.js';
import { hashDistModules } from '../module-digest.js';
import { packageEntryIdentity, resolvedPackage } from '../package-identity.js';
import { distUrl } from '../package-root.js';
import { sharpInstallationIdentity } from '../image/sharp-installation.js';
import { ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE } from '../font/font-pua.js';
import { SYMBOL_MAPS_FILE } from '../font/symbol-maps.js';
export { detectEbookFormat } from './ebook-format.js';

const workerUrl = distUrl('ebook-worker.js');
export function workerFailure(message: string, cause: unknown, backend?: string): DocumentError {
  const failure = new DocumentError('DOCUMENT_OPERATION_FAILED', message, backend ? { backend } : {});
  Object.defineProperty(failure, 'cause', { value: cause, configurable: true, writable: true });
  return failure;
}
async function implementationIdentity(name: string) {
  const pkg = await resolvedPackage(name, fileURLToPath(import.meta.resolve(name)));
  if (pkg) return { name, version: pkg.version, sha256: await packageEntryIdentity(pkg.entry) };
  throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', `Electronic book dependency identity is unavailable: ${name}.`);
}

async function ebookImplementation() {
  const implementation = createHash('sha256');
  const [dependencies, sharp, mappings] = await Promise.all([
    Promise.all(['@lingo-reader/mobi-parser', 'fflate', 'parse5', 'iconv-lite'].map(implementationIdentity)),
    sharpInstallationIdentity(),
    Promise.all([ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE, SYMBOL_MAPS_FILE].map(file => readFile(file))),
    hashDistModules(implementation, 'ebook'),
  ]);
  for (const mapping of mappings) implementation.update(mapping);
  return { implementation, dependencies, sharp };
}

let implementationInFlight: ReturnType<typeof ebookImplementation> | undefined;

export async function ebookHealth(config: DocumentConfig): Promise<{ parseFingerprint: string }> {
  try {
    const { implementation, dependencies, sharp } = await (implementationInFlight ??= ebookImplementation().finally(() => {
      implementationInFlight = undefined;
    }));
    const policy = Object.fromEntries(['maxInputBytes', 'maxArchiveEntries', 'maxUncompressedBytes', 'maxXmlBytes', 'maxXmlDepth', 'maxXmlNodes', 'maxXmlTextChars', 'maxWorkbookObjects', 'maxRangeCells', 'maxArtifactBytes', 'maxViewBytes', 'readLimit', 'readMaxLineLength', 'maxImageBytes', 'maxImagePixels', 'maxImageDimension'].map(key => [key, config[key as keyof DocumentConfig] ?? null]));
    return { parseFingerprint: `node-ebook:${implementation.copy().update(JSON.stringify({
      dependencies, sharp, policy, recoveryMode: config.recoveryMode,
    })).digest('hex')}` };
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    if (error instanceof DocumentError) throw error;
    throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'Electronic book Node worker or dependencies are unavailable.');
  }
}

export async function readEbook(
  source: string, outputDir: string, format: string, config: DocumentConfig, signal?: AbortSignal, expectedFingerprint?: string,
  thread: ReaderThreadClient = new ReaderThread({ workerIdleMemoryMb: 0, workerIdleMs: 0 }), deferSourceImages = false,
): Promise<WorkerResult> {
  aborted(signal);
  const { parseFingerprint } = await ebookHealth(config);
  if (expectedFingerprint !== undefined && expectedFingerprint !== parseFingerprint) throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'Electronic book parser fingerprint changed before parsing.');
  const resourceDir = await mkdtemp(join(tmpdir(), 'dsh-ebook-'));
  let worker: Worker | undefined;
  let usedBytes: number | undefined;
  try {
    const request: EbookRequest = { source, outputDir, format, config, fingerprint: parseFingerprint, resourceDir, deferSourceImages };
    const limits = { maxOldGenerationSizeMb: resolveWorkerHeapMb(config, 'default'), maxYoungGenerationSizeMb: 32, stackSizeMb: 4 };
    const active = worker = await thread.acquire(workerUrl, limits, signal, parseFingerprint);
    return await new Promise<WorkerResult>((resolve, reject) => {
      const cancel = () => done(abortError());
      const timer = setTimeout(() => done(new DocumentError('DOCUMENT_TIMEOUT', 'Electronic book parsing timed out.',
        { retryable: true, backend: 'node-ebook' })), config.totalTimeoutMs);
      const failed = (error: Error & { code?: string }) => {
        if (memoryFailure(error) || error.code === 'ERR_WORKER_OUT_OF_MEMORY') {
          done(new DocumentError('DOCUMENT_TOO_LARGE', 'Electronic book worker reached its memory limit; increase workerMemoryLimitMb to parse this book.',
            { backend: 'node-ebook', reason: 'memory-exhausted' }));
        } else done(workerFailure('Electronic book worker failed.', error, 'node-ebook'));
      };
      const exited = (code: number) => done(new DocumentError('DOCUMENT_OPERATION_FAILED',
        `Electronic book worker exited before its result (${code}).`, { backend: 'node-ebook' }));
      const message = (reply: { ok?: boolean; result?: WorkerResult; error?: EbookWorkerFailure; usedBytes?: number }) => {
        if (reply?.ok && reply.result?.parserFingerprint === parseFingerprint) {
          usedBytes = reply.usedBytes;
          done(undefined, reply.result);
        } else done(new DocumentError(reply?.error?.code ?? 'DOCUMENT_WORKER_PROTOCOL',
          reply?.error?.message ?? 'Invalid electronic book worker result.', reply?.error?.details));
      };
      function done(error?: Error, result?: WorkerResult) {
        clearTimeout(timer);
        signal?.removeEventListener('abort', cancel);
        active.off('error', failed).off('exit', exited).off('message', message);
        if (error) reject(error); else resolve(result!);
      }
      active.once('error', failed).once('exit', exited).once('message', message);
      signal?.addEventListener('abort', cancel, { once: true });
      if (signal?.aborted) cancel();
      else try { active.postMessage(request); } catch (error) { failed(error as Error); }
    });
  } finally {
    if (worker) await thread.release(worker, signal?.aborted ? undefined : usedBytes);
    await rm(resourceDir, { recursive: true, force: true });
  }
}

export interface ImageRaster {
  image: Buffer; width: number; height: number; frames: number; orientation: number;
  background?: import('../resource-types.js').ImageBackground;
}
export type ImageRequest = { image: Buffer; dependencies: Record<string, Buffer>; targetMediaType?: undefined }
  | { image: Buffer; targetMediaType: ImageMediaType; autoBackground?: boolean }
  | { overview: OverviewRequest; targetMediaType: ImageMediaType };

export async function runImageWorker(input: ImageRequest, config: DocumentConfig, signal?: AbortSignal): Promise<ImageRaster> {
  aborted(signal);
  const sources = 'overview' in input ? input.overview.panels.map(panel => panel.image) : [input.image];
  const dependencies = 'dependencies' in input ? Object.values(input.dependencies) : [];
  if (sources.some(image => image.length > config.maxImageBytes)
    || [...sources, ...dependencies].reduce((n, image) => n + image.length, 0) > config.maxArtifactBytes) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'Image input exceeds its byte budget.');
  }
  const { targetMediaType } = input;
  const worker = new Worker(workerUrl, { workerData: { operation: 'image', ...input, config },
    resourceLimits: { maxOldGenerationSizeMb: resolveWorkerHeapMb(config, 'image'), maxYoungGenerationSizeMb: 32, stackSizeMb: 4 },
    execArgv: [],
  });
  try {
    return await new Promise<ImageRaster>((resolve, reject) => {
      let settled = false;
      const done = (error?: Error, result?: ImageRaster) => { if (settled) return; settled = true; clearTimeout(timer); signal?.removeEventListener('abort', cancel); if (error) reject(error); else resolve(result!); };
      const cancel = () => done(abortError());
      const timer = setTimeout(() => done(new DocumentError('DOCUMENT_TIMEOUT', 'Image rendering timed out.', { retryable: true })), Math.max(1, config.totalTimeoutMs));
      signal?.addEventListener('abort', cancel, { once: true });
      worker.once('error', error => {
        const oom = memoryFailure(error);
        if (oom || (error as NodeJS.ErrnoException)?.code === 'ERR_WORKER_OUT_OF_MEMORY') {
          done(new DocumentError(
            'DOCUMENT_TOO_LARGE',
            'Image worker reached its memory limit; increase workerMemoryLimitMb if needed.',
            { backend: 'node-ebook', reason: 'memory-exhausted' },
          ));
          return;
        }
        done(workerFailure('Image worker failed.', error));
      });
      worker.once('exit', code => { if (!settled) done(new DocumentError('DOCUMENT_OPERATION_FAILED', `Image worker exited before its result (${code}).`)); });
      worker.once('message', message => {
        if (!message?.ok) { done(new DocumentError(message?.error?.code ?? 'DOCUMENT_WORKER_PROTOCOL', message?.error?.message ?? 'Invalid image worker response.', message?.error?.details)); return; }
        const result = message.result;
        if (!(result?.image instanceof Uint8Array)) { done(new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Image worker did not return image bytes.')); return; }
        const bytes = Buffer.from(result.image);
        try {
          const info = inspectOriginalImage(bytes, 'overview' in input ? input.overview : config, targetMediaType ?? 'image/png');
          if (!info || info.width !== result.width || info.height !== result.height) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Image worker returned unexpected bytes or dimensions.');
          done(undefined, { ...result, image: bytes });
        } catch (error) { done(error as Error); }
      });
      if (signal?.aborted) cancel();
    });
  } finally { await worker.terminate(); }
}
