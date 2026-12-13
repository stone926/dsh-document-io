import { ReaderThread } from './reader-thread.js';
import type { EbookRequest } from './ebook-worker.js';
import type { EbookWorkerFailure } from './ebook-worker-failure.js';
import { Worker } from 'node:worker_threads';
import type { ImageMediaType } from '@deepseek-ai/dsh-attachment';
import { inspectOriginalImage } from './original-image.js';
import { createHash } from 'node:crypto';
import { readFile, readdir, mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { resolveWorkerHeapMb } from './config.js';
import type { DocumentConfig } from './service-types.js';
import type { WorkerResult } from './worker-types.js';
import { aborted, abortError, DocumentError, memoryFailure } from './errors.js';
import { packageEntryIdentity, resolvedPackage } from './package-identity.js';
import { sharpInstallationIdentity } from './sharp-installation.js';
import { RECOVERY_POLICY_VERSION } from './recovery-policy.js';
import { ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE } from './font-pua.js';
import { SYMBOL_MAPS_FILE } from './symbol-maps.js';
export { detectEbookFormat } from './ebook-format.js';

const workerUrl = new URL('./ebook-worker.js', import.meta.url);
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
const implementationModules = [
  'document-formats', 'ebook-packing', 'value-interner', 'ebook-parser', 'ebook-reading', 'ebook-format', 'ebook-mobi', 'ebook-kf8-text', 'ebook-archive',
  'ebook-styles', 'ebook-images', 'ebook-package', 'ebook-xml', 'ebook-fonts', 'font-sfnt', 'font-cmap', 'ebook-media', 'media-containers',
  'ebook-kindle-resources', 'ebook-css-resources', 'ebook-warning-policy', 'ebook-text-encoding', 'png-animation',
  'ebook-character-recovery', 'font-pua', 'font-pua-policy', 'font-pua-diagnostics', 'font-glyph-names', 'font-post',
  'symbol-maps', 'recovery-policy',
  'image-delivery', 'original-image', 'gif-image', 'image-exif', 'jpeg-image', 'png-image', 'webp-image',
  'sharp-installation', 'sharp-runtime', 'package-identity',
];

async function ebookImplementation() {
  const [dependencies, sharp, worker, moduleNames] = await Promise.all([
    Promise.all(['@lingo-reader/mobi-parser', 'fflate', 'parse5', 'iconv-lite'].map(implementationIdentity)),
    sharpInstallationIdentity(),
    readFile(workerUrl),
    readdir(new URL('./', workerUrl)),
  ]);
  const names = new Set(moduleNames);
  const modules = implementationModules.filter(module => names.has(`${module}.js`));
  const sources = await Promise.all(modules.map(module => readFile(new URL(`./${module}.js`, workerUrl))));
  const mappings = await Promise.all([ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE, SYMBOL_MAPS_FILE].map(file => readFile(file)));
  const implementation = createHash('sha256').update(worker);
  for (const source of [...sources, ...mappings]) implementation.update(source);
  return { implementation, dependencies, sharp };
}

let implementationInFlight: ReturnType<typeof ebookImplementation> | undefined;

export async function ebookHealth(config: DocumentConfig): Promise<{ parseFingerprint: string }> {
  try {
    const { implementation, dependencies, sharp } = await (implementationInFlight ??= ebookImplementation().finally(() => {
      implementationInFlight = undefined;
    }));
    const policy = Object.fromEntries(['maxInputBytes', 'maxArchiveEntries', 'maxUncompressedBytes', 'maxXmlBytes', 'maxXmlDepth', 'maxXmlNodes', 'maxXmlTextChars', 'maxWorkbookObjects', 'maxRangeCells', 'maxArtifactBytes', 'maxViewBytes', 'readLimit', 'readMaxLineLength', 'maxImageBytes', 'maxImagePixels', 'maxImageDimension'].map(key => [key, config[key as keyof DocumentConfig] ?? null]));
    return { parseFingerprint: `node-ebook-v5:${implementation.copy().update(JSON.stringify({
      dependencies, sharp, policy, recoveryMode: config.recoveryMode, recoveryPolicyVersion: RECOVERY_POLICY_VERSION,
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
  thread = new ReaderThread({ workerIdleMemoryMb: 0, workerIdleMs: 0 }), deferSourceImages = false,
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
        { retryable: true, backend: 'node-ebook' })), config.parseTimeoutMs);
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

export interface EbookRaster { image: Buffer; width: number; height: number; frames: number; orientation: number }
export async function renderEbookImage(image: Buffer, dependencies: Record<string, Buffer>, config: DocumentConfig, signal?: AbortSignal, targetMediaType?: ImageMediaType): Promise<EbookRaster> {
  aborted(signal);
  if (image.length > config.maxImageBytes || Object.values(dependencies).reduce((n, value) => n + value.length, image.length) > config.maxArtifactBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Electronic book image input exceeds its byte budget.');
  const worker = new Worker(workerUrl, { workerData: { operation: 'image', image, dependencies, config, targetMediaType }, resourceLimits: { maxOldGenerationSizeMb: resolveWorkerHeapMb(config, 'image'), maxYoungGenerationSizeMb: 32, stackSizeMb: 4 }, execArgv: [] });
  try {
    return await new Promise<EbookRaster>((resolve, reject) => {
      let settled = false;
      const done = (error?: Error, result?: EbookRaster) => { if (settled) return; settled = true; clearTimeout(timer); signal?.removeEventListener('abort', cancel); if (error) reject(error); else resolve(result!); };
      const cancel = () => done(abortError());
      const timer = setTimeout(() => done(new DocumentError('DOCUMENT_TIMEOUT', 'Electronic book image rendering timed out.', { retryable: true })), Math.max(1, config.parseTimeoutMs));
      signal?.addEventListener('abort', cancel, { once: true });
      worker.once('error', error => {
        const oom = memoryFailure(error);
        if (oom || (error as NodeJS.ErrnoException)?.code === 'ERR_WORKER_OUT_OF_MEMORY') {
          done(new DocumentError(
            'DOCUMENT_TOO_LARGE',
            'Electronic book image worker reached its memory limit; increase workerMemoryLimitMb if needed.',
            { backend: 'node-ebook', reason: 'memory-exhausted' },
          ));
          return;
        }
        done(workerFailure('Electronic book image worker failed.', error));
      });
      worker.once('exit', code => { if (!settled) done(new DocumentError('DOCUMENT_OPERATION_FAILED', `Electronic book image worker exited before its result (${code}).`)); });
      worker.once('message', message => {
        if (!message?.ok) { done(new DocumentError(message?.error?.code ?? 'DOCUMENT_WORKER_PROTOCOL', message?.error?.message ?? 'Invalid electronic book image response.', message?.error?.details)); return; }
        const result = message.result;
        if (!(result?.image instanceof Uint8Array)) { done(new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Image worker did not return image bytes.')); return; }
        const bytes = Buffer.from(result.image);
        try {
          const info = inspectOriginalImage(bytes, config, targetMediaType ?? 'image/png');
          if (!info || info.width !== result.width || info.height !== result.height) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Image worker returned unexpected bytes or dimensions.');
          done(undefined, { ...result, image: bytes });
        } catch (error) { done(error as Error); }
      });
      if (signal?.aborted) cancel();
    });
  } finally { await worker.terminate(); }
}
