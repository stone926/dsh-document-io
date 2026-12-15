import { createHash } from 'node:crypto';
import { rm } from 'node:fs/promises';
import type { DocumentConfig, ServiceArgs, ParseMetadata, DerivedArtifact } from '../service-types.js';
import { officeFingerprint as fingerprint } from '../office/office-host.js';
import { cachedArtifact, readArtifactsWithin } from '../cache.js';
import { pdfStructurePolicy } from './pdf-native-policy.js';
import { DocumentError, aborted, assertWorkerProtocol as protocol } from '../errors.js';
import { validateResult } from '../validate-result.js';
import { currentRecoveryMode, RECOVERY_POLICY_VERSION } from '../recovery-policy.js';
import type { DocumentService } from '../document-service.js';

function digest(value: string | Uint8Array): string {
  return createHash('sha256').update(value).digest('hex');
}

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value);
}

function pdfPageFromDocument(document: DerivedArtifact, page: number, config: DocumentConfig): DerivedArtifact {
  const readJson = (name: string) => JSON.parse(cachedArtifact(document, name).toString('utf8'));
  const raw = readJson('raw.json'), index = readJson('page-index.json'), mappings = readJson('source-map.json'), diagnostics = readJson('diagnostics.json');
  const entry = index.pages.find((entry: { page: number }) => entry.page === page);
  if (!entry) throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', `Page must be from 1 to ${document.metadata.pageCount}.`);
  const selection = { kind: 'pages' as const, pages: [page] }, totalLines = entry.endLine - entry.startLine + 1;
  const startLine = entry.startLine;
  const diagnostic = diagnostics.pages.find((entry: { page: number }) => entry.page === page);
  const metadata: ParseMetadata = { ...document.metadata, page, selection, totalLines,
    coverage: { ...document.metadata.coverage, processedUnits: 1, totalUnits: 1, semanticQuality: diagnostic.semanticQuality } };
  delete metadata.derivedId;
  const bytes = (value: unknown) => Buffer.from(JSON.stringify(value));
  const artifacts: Record<string, Buffer> = {
    'reading.txt': Buffer.from(cachedArtifact(document, 'reading.txt').toString('utf8').slice(0, -1).split('\n').slice(entry.startLine - 1, entry.endLine).join('\n') + '\n'),
    'raw.json': bytes({ ...raw, selection, pages: raw.pages.filter((entry: { page: number }) => entry.page === page) }),
    'page-index.json': bytes({ ...index, selection, totalLines, pages: [{ ...entry, markerLine: 1, startLine: 1, endLine: totalLines,
      readingRange: { startLine: 1, endLine: totalLines }, sourceTextPointer: '/pages/0/text' }] }),
    'source-map.json': bytes({ ...mappings, totalLines, lines: mappings.lines.filter((entry: { page: number }) => entry.page === page)
      .map((entry: { line: number }) => ({ ...entry, line: entry.line - startLine + 1 })) }),
    'diagnostics.json': bytes({ ...diagnostics, semanticQuality: diagnostic.semanticQuality, counts: diagnostic.counts,
      alerts: diagnostics.alerts.filter((entry: { page: number }) => entry.page === page), pages: [diagnostic] }),
  };
  const names: Record<string, string> = { view: 'reading.txt', raw: 'raw.json', pageIndex: 'page-index.json', sourceMap: 'source-map.json', diagnostics: 'diagnostics.json' };
  artifacts['manifest.json'] = bytes({ schema: 'pdf-native-manifest-v1', ...metadata,
    artifacts: Object.fromEntries(Object.entries(names).map(([role, path]) => [role, { path, bytes: artifacts[path]!.length, sha256: digest(artifacts[path]!) }])) });
  validateResult('pdf_text_page', metadata, artifacts, config, 'pdf', page);
  return { metadata, artifacts };
}

export async function derivePdfDocumentText(service: DocumentService, args: ServiceArgs): Promise<DerivedArtifact> {
  const recoveryMode = args.recoveryMode ?? currentRecoveryMode(service.config.recoveryMode);
  const config = { ...service.config, recoveryMode };
  if (args.format !== 'pdf') throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Native PDF text requires a PDF source.');
  if (args.page !== undefined && (!Number.isSafeInteger(args.page) || args.page < 1)) throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', 'page must be a positive integer.');
  const signal = service.combinedSignal(args.signal);
  const worker = service.pdfTextWorker;
  await service.ready;
  const snapshot = await service.snapshot(args.source, 'pdf', signal);
  let owned = false;
  try {
    const health = await service.pdfTextHealth(signal, recoveryMode);
    if (args.parserFingerprint && args.parserFingerprint !== health.pdfTextFingerprint) throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'The fixed PDF text backend changed; read the original source again.', { retryable: true });
    const identity = { protocol: 3, representation: 'pdf-document-text-v1', security: service.securityIdentity(args.source),
      recoveryMode, recoveryPolicyVersion: RECOVERY_POLICY_VERSION,
      source: snapshot.hash, backendFingerprint: health.pdfTextFingerprint, textPolicy: health.textPolicy,
      projectionPolicy: service.pdfTextProjectionPolicy(), selection: args.page === undefined ? { kind: 'all' } : { kind: 'pages', pages: [args.page] } };
    const key = fingerprint(identity);
    const pending = service.flights.run(key, async sharedSignal => {
      owned = true;
      try {
        const hit = await service.cache.get(key, undefined, entry => {
          const bytes = Object.values(entry.sizes).reduce((sum, size) => sum + size, 0);
          if (args.page === undefined && Number(entry.metadata.pageCount) > service.config.maxDocumentPages ||
            bytes > service.config.maxArtifactBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Cached complete PDF text exceeds the current processing budget.');
        });
        aborted(sharedSignal);
        if (hit) {
          validateResult(args.page === undefined ? 'pdf_text_document' : 'pdf_text_page', hit.metadata, hit.artifacts, config, 'pdf', args.page);
          return hit;
        }
        if (args.page !== undefined) {
          const complete = await service.cache.get(fingerprint({ ...identity, selection: { kind: 'all' } }));
          if (complete) {
            const selected = pdfPageFromDocument(complete, args.page, config);
            selected.metadata.derivedId = key;
            const current = await args.source.stat(sharedSignal);
            if (!current || current.version !== snapshot.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during PDF selection; read it again.', { retryable: true });
            aborted(sharedSignal);
            await service.cache.put(key, selected.metadata, selected.artifacts);
            return selected;
          }
        }
        const op = args.page === undefined ? 'pdf_text_document' : 'pdf_text_page';
        const result = await worker.request(op, { source: snapshot.file, outputDir: snapshot.outputDir, format: 'pdf', parserFingerprint: health.pdfTextFingerprint, recoveryMode,
          ...(args.page === undefined ? {} : { page: args.page }), config: { maxInputBytes: service.config.maxInputBytes,
            ...pdfStructurePolicy(config), pdfMaxWorkers: config.pdfMaxWorkers,
            maxDocumentPages: service.config.maxDocumentPages, maxArtifactBytes: service.config.maxArtifactBytes,
            readMaxLineLength: service.config.readMaxLineLength } },
        { signal: sharedSignal, timeoutMs: service.config.totalTimeoutMs });
        aborted(sharedSignal);
        if (result.parserFingerprint !== health.pdfTextFingerprint) throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'PDF text backend changed during processing; read the source again.', { retryable: true });
        protocol(result.sourceSha256 === snapshot.hash);
        if (isPlainRecord(health.textPolicy) && health.textPolicy.puaPolicy !== undefined) protocol(fingerprint(result.textPolicy) === fingerprint(health.textPolicy));
        const names: Record<string, string> = { view: 'reading.txt', raw: 'raw.json', pageIndex: 'page-index.json', sourceMap: 'source-map.json', diagnostics: 'diagnostics.json', manifest: 'manifest.json' };
        const artifacts = await readArtifactsWithin(snapshot.outputDir!, Object.entries(names).map(([role, name]) => ({
          name, filename: result.artifacts?.[role], maxBytes: service.config.maxArtifactBytes,
        })), service.config.maxArtifactBytes, 'PDF text artifacts');
        validateResult(op, result, artifacts, config, 'pdf', args.page);
        protocol(fingerprint(result.projectionPolicy) === fingerprint(service.pdfTextProjectionPolicy()));
        const current = await args.source.stat(sharedSignal);
        if (!current || current.version !== snapshot.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during PDF extraction; read it again.', { retryable: true });
        aborted(sharedSignal);
        const metadata: ParseMetadata = { ...result, derivedId: key, sourceFormat: 'pdf', sourceVersion: snapshot.version };
        delete metadata.artifacts;
        await service.cache.put(key, metadata, artifacts);
        return { metadata, artifacts };
      } finally { if (!worker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true }); }
    }, signal);
    pending.catch(() => {});
    if (!owned) await rm(snapshot.directory, { recursive: true, force: true });
    const value = await pending;
    aborted(signal);
    const current = await args.source.stat(signal);
    if (!current || current.version !== snapshot.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during PDF extraction; read it again.', { retryable: true });
    return value;
  } finally { if (!owned) await rm(snapshot.directory, { recursive: true, force: true }); }
}
