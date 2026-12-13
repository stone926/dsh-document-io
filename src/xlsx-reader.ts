import { ReaderThread } from './reader-thread.js';
import { createHash } from 'node:crypto';
import { readFile, readdir } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { resolveWorkerHeapMb } from './config.js';
import { DocumentError, aborted, abortError } from './errors.js';
import { SYMBOL_MAPS_FILE } from './symbol-maps.js';
import { NodeDocumentJobs } from './node-document-jobs.js';
import type { DocumentConfig } from './service-types.js';
import type { WorkerClient, WorkerOperation, WorkerRequestData, WorkerRequestOptions, WorkerResult } from './worker-types.js';
import { XLSX_PARSER_FINGERPRINT } from './xlsx-package.js';
import { currentRecoveryMode, RECOVERY_POLICY_VERSION } from './recovery-policy.js';

const workerUrl = new URL('./xlsx-worker.js', import.meta.url);
const limitKeys = ['maxInputBytes', 'maxArchiveEntries', 'maxUncompressedBytes', 'maxXmlBytes', 'maxXmlDepth',
  'maxWorkbookSheets', 'maxWorkbookCells', 'maxSelectedCells', 'maxRangeCells', 'maxSharedStrings',
  'maxSharedStringBytes', 'maxXmlNodes', 'maxXmlTextChars', 'maxWorkbookObjects', 'maxViewBytes', 'maxArtifactBytes', 'readMaxLineLength',
  'maxImageBytes', 'maxImagePixels', 'maxImageDimension', 'maxChartCells', 'maxChartFallbackBytes', 'maxDiagramNodes', 'maxDiagramConnections', 'maxDiagramDepth',
  'mermaidMaxNodes', 'mermaidMaxEdges', 'mermaidMaxNodeChars', 'maxWorksheetRules', 'maxDefinedNamesInIndex'] as const;

async function implementationDigest() {
  const dir = new URL('./', workerUrl);
  const files = (await readdir(fileURLToPath(dir))).filter(name => /^(xlsx-.*|ooxml-.*|mermaid-projection|embedded-(?:office-artifacts|document-payload)|cfb-.*|legacy-.*|pptx-ole-native|zip-inflate|xml-feed|opc-paths|symbol-maps|font-pua-policy)\.js$/.test(name)).sort();
  const hash = createHash('sha256').update(XLSX_PARSER_FINGERPRINT);
  for (const name of files) hash.update(await readFile(new URL(name, dir)));
  hash.update(await readFile(SYMBOL_MAPS_FILE));
  return hash.digest('hex');
}

interface Reply { usedBytes?: number; result?: WorkerResult; error?: { code: string; message: string; details: Record<string, unknown> } }

export class XlsxReader implements WorkerClient {
  readonly cleanupFailure = null;
  private identity?: Promise<string>;
  private readonly thread: ReaderThread;
  private controller = new AbortController();
  private jobs: NodeDocumentJobs;
  constructor(private config: DocumentConfig) {
    this.thread = new ReaderThread(config);
    this.jobs = new NodeDocumentJobs(config.maxQueuedJobs);
  }

  async request(op: WorkerOperation, data: WorkerRequestData = {}, options: WorkerRequestOptions = {}): Promise<WorkerResult> {
    const signal = options.signal ? AbortSignal.any([options.signal, this.controller.signal]) : this.controller.signal;
    aborted(signal);
    const recoveryMode = data.recoveryMode ?? currentRecoveryMode(data.config?.recoveryMode ?? this.config.recoveryMode);
    const limits = Object.fromEntries(limitKeys.map(key => [key, this.config[key]]));
    const implementation = await (this.identity ??= implementationDigest().catch(error => { this.identity = undefined; throw error; }));
    const fingerprint = createHash('sha256').update(implementation)
      .update(JSON.stringify({ limits, recoveryMode, recoveryPolicyVersion: RECOVERY_POLICY_VERSION })).digest('hex');
    if (op === 'health') return { workbookFingerprint: fingerprint, format: 'xlsx' };
    if (op !== 'parse' && op !== 'inspect' && op !== 'prepare_range' && op !== 'prepare_slide_pdf' && op !== 'workbook_inventory') {
      throw new TypeError('Unknown native workbook operation.');
    }
    if (data.parserFingerprint && data.parserFingerprint !== fingerprint) throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'Workbook parser changed before reading.', { retryable: true });
    const layout = op === 'prepare_range' || op === 'prepare_slide_pdf' || op === 'inspect';
    const task = { op, source: data.source, outputDir: data.outputDir, format: data.format, pageLimit: data.pageLimit, recoveryMode: layout ? 'strict' : recoveryMode,
      worksheetProbe: data.worksheetProbe, allWorksheets: data.allWorksheets, selection: data.selection, valueOrigin: data.valueOrigin, config: { ...limits, maxDocumentPages: this.config.maxDocumentPages,
        parseTimeoutMs: this.config.parseTimeoutMs, metadataTimeoutMs: this.config.metadataTimeoutMs }, fingerprint };
    return this.jobs.run(async () => {
      aborted(signal);
      const worker = await this.thread.acquire(workerUrl, {
        maxOldGenerationSizeMb: resolveWorkerHeapMb(this.config, 'default'), maxYoungGenerationSizeMb: 24,
      }, signal);
      let usedBytes: number | undefined;
      try {
        return await new Promise<WorkerResult>((resolve, reject) => {
          const cancel = () => finish(abortError());
          const deadline = setTimeout(() => finish(new DocumentError('DOCUMENT_TIMEOUT', 'Workbook processing exceeded its deadline.', { stage: op, retryable: true })), options.timeoutMs ?? this.config.parseTimeoutMs);
          const failed = (error: Error & { code?: string }) => {
            const exhausted = error.code === 'ERR_WORKER_OUT_OF_MEMORY';
            finish(new DocumentError(exhausted ? 'DOCUMENT_TOO_LARGE' : 'DOCUMENT_OPERATION_FAILED', exhausted ? 'Workbook exceeds the worker memory limit.' : 'Workbook worker failed.', { stage: op }));
          };
          const exited = () => finish(new DocumentError('DOCUMENT_OPERATION_FAILED', 'Workbook worker exited before returning its result.', { stage: op }));
          const message = (reply: Reply) => {
            if (reply.error) finish(new DocumentError(reply.error.code, reply.error.message, reply.error.details));
            else if (reply.result) { usedBytes = reply.usedBytes; finish(undefined, reply.result); }
            else finish(new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid workbook worker result.'));
          };
          function finish(error?: Error, value?: WorkerResult) {
            clearTimeout(deadline);
            signal.removeEventListener('abort', cancel);
            worker.off('error', failed).off('exit', exited).off('message', message);
            if (error) reject(error); else resolve(value!);
          }
          worker.once('error', failed).once('exit', exited).once('message', message);
          signal.addEventListener('abort', cancel, { once: true });
          if (signal.aborted) cancel();
          else { try { worker.postMessage(task); } catch { exited(); } }
        });
      } finally {
        await this.thread.release(worker, signal.aborted ? undefined : usedBytes);
      }
    }, signal);
  }

  async dispose() {
    this.controller.abort();
    await this.thread.dispose();
  }
}
