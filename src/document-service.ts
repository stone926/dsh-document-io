import type { PageSelection } from './view/pages.js';
import type { DocumentConfig, PartialDocumentConfig, Source, SourceSnapshot, ServiceArgs, ServiceDependencies, ParseMetadata, DerivedArtifact, RenderResult, RenderBatchResult, ContainerPreparation, PageRenderResult } from './service-types.js';
import { DOC_FIELD_VISIBILITY_PREPARATION } from './service-types.js';
import type { WorkerClient, WorkerResult } from './worker-types.js';
import { OfficeHost, officeFingerprint as fingerprint } from './office/office-host.js';
import { assertOfficeFileSource, HostOfficeFiles } from './office/host-office-files.js';
import { createHash, randomUUID } from 'node:crypto';
import { mkdir, open, rm, writeFile, copyFile, readFile, link, lstat } from 'node:fs/promises';
import { join, resolve, relative, sep } from 'node:path';
import { workspacePaths, prepareWorkspaceCache } from './paths.js';
import { ArtifactCache, SingleFlight, cachedArtifact, hashArtifact, readArtifact } from './cache.js';
import { PdfWorker, sharePdfWorkers } from './pdf/pdf-worker-client.js';
import { pdfProjectionPolicy, pdfStructurePolicy } from './pdf/pdf-native-policy.js';
import { OfficeWorker } from './office/office-worker-client.js';
import { DocumentError, aborted, abortError, assertWorkerProtocol as protocol } from './errors.js';
import { validateResult } from './validate-result.js';
import { loadPictureArtifacts } from './image/picture-resources.js';
import { OfficePdfAdapter } from './office/office-pdf-adapter.js';
import { OfficeNormalizer } from './office/office-normalizer.js';
import { OfficeRangeRenderer } from './office/office-range-renderer.js';
import { sourceSlideMap, slideMappingError } from './office/office-slide-map.js';
import { convertOfficeDocument } from './office/office-conversion.js';
import type { OfficeConversionResult } from './office/office-export.js';
import { normalizeSelection } from './selection.js';
import { DocumentResources } from './document-resources.js';
import { InputSnapshots } from './input-snapshots.js';
import { ReaderThread } from './reader-thread.js';
import { EBOOK_SOURCES } from './ebook/ebook-packing.js';
import { ebookHealth, readEbook, renderEbookImage, detectEbookFormat } from './ebook/ebook-reader.js';
import { isDocumentFormat, isEbook, isPresentation, isWorkbook, type OfficeConversionExportFormat, type OfficeFormat } from './document-formats.js';
import { loadEbookAssets, ebookAssetByteLimit } from './ebook/ebook-assets.js';
import { createReadStream } from 'node:fs';
import { XlsxReader } from './xlsx/xlsx-reader.js';
import { WordReader } from './word/word-reader.js';
import type { WordReaderClient } from './word/word-reader-types.js';
import { detectZipDocument } from './xlsx/xlsx-package.js';
import { detectCfbDocument, hasCfbSignature } from './cfb/cfb-directory.js';
import { NodeDocumentJobs } from './node-document-jobs.js';
import { DEFAULT_CONFIG, DEFAULT_HOST_MAX_READ_IMAGES, resolveConfig } from './config.js';
import { PDF_PHYSICAL_MAX_DIMENSION } from './pdf/pdf-native-policy.js';
import { keepDecodedStructure } from './decoded-structure.js';
import { loadEmbeddedOfficeArtifacts } from './office/embedded-office-artifacts.js';
import { loadWorkbookImageArtifacts } from './xlsx/xlsx-rich-images.js';
import { currentRecoveryMode, RECOVERY_POLICY_VERSION } from './recovery-policy.js';
import { pageImageConfig, renderedImage, renderOffice as renderOfficeImpl, renderPdfPages as renderPdfPagesImpl, renderOfficePages as renderOfficePagesImpl, renderWorksheetAreas as renderWorksheetAreasImpl, renderRange as renderRangeImpl } from './document-render-service.js';
import { derivePdfDocumentText as derivePdfDocumentTextImpl } from './pdf/pdf-document-service.js';

export const DEFAULTS: Readonly<DocumentConfig> = DEFAULT_CONFIG;
const LEGACY: Readonly<Record<string, string>> = Object.freeze({ doc: 'docx', xls: 'xlsx', ppt: 'pptx' });

function digest(value: string | Uint8Array) { return createHash('sha256').update(value).digest('hex'); }
const PDF_HEADER = Buffer.from('%PDF-');
const MAX_VERIFIED_SOURCES = 256;

export interface VerifiedSourceRecord {
  hash: string;
  format: string;
  version: string;
  size: number;
  cfb?: boolean;
}

interface ParseOptions { forPublication: boolean; allWorksheets?: true }

export class DocumentService {
  config: DocumentConfig; cacheRoot: string; workspace: string; root: string; ready: Promise<unknown>;
  cache: ArtifactCache<ParseMetadata>; officeWorker: WorkerClient; workbookWorker: WorkerClient; rendererWorker: WorkerClient; resources: DocumentResources;
  wordReader: WordReaderClient;
  readonly officeHost: OfficeHost;
  officeFiles: HostOfficeFiles; normalizer: OfficeNormalizer; rangeRenderer: OfficeRangeRenderer; officePdf: OfficePdfAdapter;
  flights: SingleFlight; normalizationFlights: SingleFlight; closed: boolean; closing: Promise<void> | null;
  activeSnapshots: number; operations: Set<Promise<unknown>>; controller: AbortController;
  private readonly routedSnapshots = new InputSnapshots();
  detectedFormats = new Map<string, { format: string; mainPartBytes?: number }>();
  private nativeWorker?: WorkerClient;
  private readonly releaseIdlePdf?: () => Promise<void>;
  private nativeHealth = new Map<ReturnType<typeof currentRecoveryMode>, { generation: number; policy: string; result: WorkerResult }>();
  private nativeHealthFlights = new SingleFlight();
  private verifiedSources = new Map<string, VerifiedSourceRecord>();
  private readonly authorizedSources = new WeakMap<Source, VerifiedSourceRecord>();
  private ebookJobs: NodeDocumentJobs;
  private readonly ebookThread: ReaderThread;
  private formatJobs: NodeDocumentJobs;
  get pdfTextWorker(): WorkerClient {
    return this.nativeWorker ??= new PdfWorker(this.config, this.root);
  }
  constructor(config: PartialDocumentConfig = {}, dependencies: ServiceDependencies = {} as ServiceDependencies) {
    this.config = resolveConfig(config);
    this.ebookThread = new ReaderThread(this.config);
    this.ebookJobs = new NodeDocumentJobs(this.config.maxQueuedJobs);
    this.formatJobs = new NodeDocumentJobs(this.config.maxQueuedJobs);
    this.cacheRoot = workspacePaths(dependencies.workspace).cache;
    this.workspace = resolve(dependencies.workspace);
    this.root = join(this.cacheRoot, `host-${process.pid}-${randomUUID()}`);
    this.ready = prepareWorkspaceCache(this.workspace, this.root);
    this.ready.catch(() => {});
    this.cache = new ArtifactCache<ParseMetadata>(join(this.root, 'cache'), this.config.cacheMaxBytes);
    this.workbookWorker = dependencies.workbookWorker ?? new XlsxReader(this.config);
    this.officeWorker = dependencies.officeWorker ?? new OfficeWorker(this.config, this.root);
    if (dependencies.pdfTextWorker || dependencies.rendererWorker) {
      this.nativeWorker = dependencies.pdfTextWorker;
      this.rendererWorker = dependencies.rendererWorker ?? new PdfWorker(this.config, this.root);
    } else {
      const shared = sharePdfWorkers(new PdfWorker(this.config, this.root), new PdfWorker(this.config, this.root));
      this.nativeWorker = shared.text;
      this.rendererWorker = shared.renderer;
      this.releaseIdlePdf = shared.releaseIdle;
    }
    this.wordReader = dependencies.wordReader ?? new WordReader(this.config, this.releaseIdlePdf);
    this.resources = new DocumentResources(this, dependencies.decodedStates);
    this.officeHost = new OfficeHost(dependencies.getOfficeProvider ?? (() => dependencies.provider));
    this.officeFiles = new HostOfficeFiles(this.officeHost, { maxInputBytes: this.config.maxInputBytes, maxOutputBytes: this.config.maxArtifactBytes });
    this.normalizer = dependencies.normalizer ?? new OfficeNormalizer({ files: this.officeFiles,
      maxArchiveEntries: this.config.maxArchiveEntries, maxUncompressedBytes: this.config.maxUncompressedBytes });
    this.rangeRenderer = dependencies.rangeRenderer || new OfficeRangeRenderer({ host: this.officeHost,
      maxInputBytes: this.config.maxInputBytes, maxOutputBytes: this.config.maxImageBytes,
      maxReadImages: DEFAULT_HOST_MAX_READ_IMAGES, maxReadImageBytes: this.config.maxArtifactBytes,
      maxImagePixels: this.config.maxImagePixels,
      maxImageDimension: PDF_PHYSICAL_MAX_DIMENSION, renderDpi: this.config.renderDpi, maxRangeCells: this.config.maxRangeCells });
    this.officePdf = dependencies.officePdf || new OfficePdfAdapter({
      host: this.officeHost,
      maxInputBytes: this.config.maxInputBytes, maxOutputBytes: this.config.maxArtifactBytes,
      validateInput: (bytes, format, signal, sourceSlides) => this.inspectOfficeBytes(bytes, format, signal, sourceSlides),
    });
    this.flights = new SingleFlight(this.config.maxQueuedJobs + 1);
    this.normalizationFlights = new SingleFlight(this.config.maxQueuedJobs + 1);
    this.closed = false;
    this.closing = null;
    this.activeSnapshots = 0;
    this.operations = new Set();
    this.controller = new AbortController();
  }

  async snapshot(source: Source, format: string, signal?: AbortSignal) {
    aborted(signal);
    return this.stageSource(source, format, signal, await this.routedSnapshots.resolve(source, signal));
  }

  private async stageSource(source: Source, format: string, signal?: AbortSignal, staged?: SourceSnapshot) {
    aborted(signal);
    if (!isDocumentFormat(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Unsupported document format.');
    if (this.activeSnapshots >= this.config.maxQueuedJobs + 1) throw new DocumentError('DOCUMENT_BUSY', 'Document input queue is full.', { retryable: true });
    this.activeSnapshots++;
    const directory = join(this.root, 'jobs', randomUUID());
    try {
      await this.ready;
      await mkdir(directory, { mode: 0o700 });
      const before = await source.stat(signal);
      if (!before || before.kind !== 'file') throw new DocumentError('FS_NOT_REGULAR_FILE', 'Document source must be a regular file.');
      if (before.version === undefined) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Filesystem does not provide a source version; a consistent document view cannot be verified.');
      if (source.version !== undefined && source.version !== before.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed before the snapshot; read it again.', { retryable: true });
      if (before.size !== undefined && before.size > this.config.maxInputBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Document exceeds the configured input size limit.');
      const file = join(directory, `source.${format}`);
      const outputDir = join(directory, 'output');
      await mkdir(outputDir, { mode: 0o700 });
      const { hash, size, cfb } = staged && staged.version === before.version && await this.linkStaged(staged, file)
        || await this.copySource(source, file, signal);
      aborted(signal);
      const after = await source.stat(signal);
      if (!after || before.version !== after.version || (before.size !== undefined && before.size !== size)) {
        throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed while taking its snapshot; read it again.', { retryable: true });
      }
      return { directory, file, outputDir, hash, cfb, version: before.version };
    } catch (error) {
      await rm(directory, { recursive: true, force: true });
      throw error;
    } finally { this.activeSnapshots--; }
  }

  private async copySource(source: Source, file: string, signal?: AbortSignal): Promise<{ hash: string; size: number; cfb?: boolean }> {
    const handle = await open(file, 'wx', 0o600);
    let size = 0;
    const hash = createHash('sha256');
    const header = Buffer.alloc(8);
    try {
      for await (const chunk of await source.open(signal)) {
        aborted(signal);
        if (!(chunk instanceof Uint8Array)) throw new TypeError('FS snapshot requires byte chunks');
        if (size < header.length) header.set(chunk.subarray(0, header.length - size), size);
        size += chunk.length;
        if (size > this.config.maxInputBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Document exceeds the configured input size limit.');
        hash.update(chunk);
        let position = 0;
        while (position < chunk.length) {
          const { bytesWritten } = await handle.write(chunk, position, chunk.length - position);
          if (!bytesWritten) throw new DocumentError('FS_IO_ERROR', 'Cannot write the document snapshot.');
          position += bytesWritten;
        }
      }
    } finally { await handle.close(); }
    const digest = hash.digest('hex');
    if (header.subarray(0, PDF_HEADER.length).equals(PDF_HEADER) && !this.detectedFormats.has(digest)) this.rememberFormat(digest, { format: 'pdf' });
    return { hash: digest, size, cfb: hasCfbSignature(header) };
  }

  private async linkStaged(staged: SourceSnapshot, file: string): Promise<{ hash: string; size: number; cfb?: boolean } | undefined> {
    try {
      await link(staged.file, file);
      return { hash: staged.hash, cfb: staged.cfb, size: (await lstat(file)).size };
    } catch {
      await rm(file, { force: true });
      return undefined;
    }
  }

  private async contentFormat(bytes: Buffer, signal?: AbortSignal) {
    if (bytes.subarray(0, PDF_HEADER.length).equals(PDF_HEADER)) return { format: 'pdf' };
    if (bytes.subarray(0, 4).toString('hex') === '504b0304') {
      let mainPartBytes: number | undefined;
      const format = await detectZipDocument(bytes, this.config, signal, size => { mainPartBytes = size; });
      if (!format) throw new DocumentError('DOCUMENT_TYPE_MISMATCH', 'ZIP package has no supported document main part.', { stage: 'inspect' });
      return { format, mainPartBytes };
    }
    const format = detectEbookFormat(bytes, this.config) ?? (hasCfbSignature(bytes) ? detectCfbDocument(bytes, this.config) : undefined);
    return format && { format };
  }
  async detectSnapshotFormat(snapshot: SourceSnapshot, hint: string, signal?: AbortSignal, content?: Buffer | (() => Promise<Buffer>)): Promise<string> {
    const cached = this.detectedFormats.get(snapshot.hash);
    if (cached) return cached.format;
    if (snapshot.cfb) {
      aborted(signal);
      const format = detectCfbDocument(snapshot.file, this.config);
      this.rememberFormat(snapshot.hash, { format });
      return format;
    }
    const bytes = typeof content === 'function' ? await content() : content ?? await readFile(snapshot.file);
    const format = await this.contentFormat(bytes, signal);
    if (format) this.rememberFormat(snapshot.hash, format);
    return format?.format ?? hint;
  }
  shareInputSnapshot(source: Source, snapshot: SourceSnapshot) { this.routedSnapshots.set(source, snapshot); }
  routedSnapshot(source: Source) { return this.routedSnapshots.get(source); }
  withReadingInput<T>(source: Source, format: string, hash: string, work: () => Promise<T>) {
    return this.routedSnapshots.withLazyInput(source, hash, signal => this.stageSource(source, format, signal), work);
  }

  private verifiedSourceKey(source: Source): string | undefined {
    if (source.isArchived || source.embedding) return undefined;
    if (typeof source.authorizeContent !== 'function') return undefined;
    if (typeof source.version !== 'string' || !source.version.length) return undefined;
    if (typeof source.size !== 'number' || !Number.isSafeInteger(source.size) || source.size < 0) return undefined;
    return JSON.stringify([source.world ?? 'host-private', source.identity, source.version, source.size]);
  }

  rememberVerifiedSource(source: Source, snapshot: Pick<SourceSnapshot, 'hash' | 'version' | 'cfb'>, format: string): void {
    const key = this.verifiedSourceKey(source);
    if (!key || !snapshot.version || snapshot.version !== source.version) return;
    if (this.verifiedSources.has(key)) {
      this.verifiedSources.delete(key);
    } else if (this.verifiedSources.size >= MAX_VERIFIED_SOURCES) {
      this.verifiedSources.delete(this.verifiedSources.keys().next().value!);
    }
    this.verifiedSources.set(key, {
      hash: snapshot.hash,
      format,
      version: snapshot.version,
      size: source.size!,
      ...(snapshot.cfb ? { cfb: true } : {}),
    });
  }

  async authorizeVerifiedSource(source: Source, signal?: AbortSignal): Promise<VerifiedSourceRecord | undefined> {
    const existing = this.authorizedSources.get(source);
    if (existing) return existing;
    const key = this.verifiedSourceKey(source);
    if (!key) return undefined;
    const cached = this.verifiedSources.get(key);
    if (!cached) return undefined;
    try {
      await source.authorizeContent!(signal);
    } catch (error) {
      const code = error && typeof error === 'object' && 'code' in error ? (error as { code?: unknown }).code : undefined;
      if (code === 'DOCUMENT_SOURCE_CHANGED' || code === 'FS_NOT_FOUND' || code === 'FS_NOT_REGULAR_FILE') {
        this.verifiedSources.delete(key);
      }
      throw error;
    }
    this.verifiedSources.delete(key);
    this.verifiedSources.set(key, cached);
    this.authorizedSources.set(source, cached);
    return cached;
  }

  withInputSnapshot<T>(args: ServiceArgs, action: (args: ServiceArgs) => Promise<T>): Promise<T> {
    return this.track(async () => {
      const signal = this.combinedSignal(args.signal);
      const existing = this.routedSnapshot(args.source);
      if (existing) return action(args);
      const verified = await this.authorizeVerifiedSource(args.source, signal);
      if (verified) {
        return action({ ...args, format: verified.format, signal });
      }
      const snapshot = await this.snapshot(args.source, args.format, signal);
      const source: Source = { ...args.source, version: snapshot.version,
        open: async function* (active?: AbortSignal) { aborted(active); yield* createReadStream(snapshot.file, { signal: active }); } };
      this.routedSnapshots.set(source, snapshot);
      try {
        const format = await this.formatJobs.run(() => this.detectSnapshotFormat(snapshot, args.format, signal), signal);
        this.rememberVerifiedSource(args.source, snapshot, format);
        return await action({ ...args, source, format, signal });
      } finally {
        this.routedSnapshots.delete(source);
        await rm(snapshot.directory, { recursive: true, force: true });
      }
    });
  }
  private rememberFormat(hash: string, format: { format: string; mainPartBytes?: number }) {
    if (this.detectedFormats.size >= 1024) this.detectedFormats.delete(this.detectedFormats.keys().next().value!);
    this.detectedFormats.set(hash, format);
  }
  resolveResource(args: { uri: string; workspace?: string; sessionId?: string; signal?: AbortSignal }) { return this.track(() => this.resources.resolveResource(args)); }
  withReading<T>(args: ServiceArgs, work: (access: import('./view/resources.js').DocumentAccess) => Promise<T>) {
    return this.track(() => this.resources.withReading({ ...args, signal: this.combinedSignal(args.signal) }, work));
  }
  readResource(args: ServiceArgs) { return this.track(() => this.resources.read({ ...args, signal: this.combinedSignal(args.signal) })); }
  readNavigation(args: ServiceArgs) {
    return this.track(() => this.resources.readNavigation({ ...args, signal: this.combinedSignal(args.signal) }));
  }
  renderResource(args: ServiceArgs) { return this.track(() => this.resources.render({ ...args, signal: this.combinedSignal(args.signal) })); }
  renderResources(args: ServiceArgs) { return this.track(() => this.resources.renderBatch({ ...args, signal: this.combinedSignal(args.signal) })); }
  exportResource(args: ServiceArgs) { return this.track(() => this.resources.export({ ...args, signal: this.combinedSignal(args.signal, this.config.exportTimeoutMs ?? 900000) })); }
  convertOfficeFile(options: { source: Source; format: OfficeFormat; targetFormat: OfficeConversionExportFormat; recalculate?: boolean; signal?: AbortSignal }): Promise<OfficeConversionResult> {
    return this.track(() => convertOfficeDocument(this, options));
  }
  render(input: ServiceArgs) {
    return this.withInputSnapshot(input, async args => {
      if (isWorkbook(args.format) && args.page === undefined && !args.selection) throw new DocumentError('INVALID_ARGS','workbook images require a print page or an enabled exact sheet/range selector',{stage:'inspect',reason:'selector-required'});
      return args.selection ? this.renderRange(args) : args.format === 'pdf' ? this.derive('render_page', args) : this.renderOffice(args);
    });
  }
  combinedSignal(signal?: AbortSignal, timeoutMs = this.config.totalTimeoutMs) {
    return AbortSignal.any([this.controller.signal, AbortSignal.timeout(timeoutMs), ...(signal ? [signal] : [])]);
  }

  securityIdentity(source: Source) {
    return { scope: source.scope ?? 'host-private', world: source.world ?? 'host-private', identity: source.identity, version: source.version };
  }

  async prepareLegacySnapshot(snapshot: SourceSnapshot, format: string, signal?: AbortSignal): Promise<SourceSnapshot> {
    if (!LEGACY[format]) return snapshot;
    const handle = await open(snapshot.file, 'r');
    let header, size;
    try {
      size = (await handle.stat()).size;
      header = Buffer.alloc(512);
      const read = await handle.read(header, 0, 512, 0);
      header = header.subarray(0, read.bytesRead);
    } finally { await handle.close(); }
    if (header.length < 512 || !header.subarray(0, 8).equals(Buffer.from('d0cf11e0a1b11ae1', 'hex'))) return snapshot;
    const shift = header.readUInt16LE(30);
    if (![9, 12].includes(shift) || size % (2 ** shift) === 0) return snapshot;
    const outputDir = join(snapshot.directory, 'prepared-container');
    await mkdir(outputDir, { mode: 0o700 });
    const result = await this.officeWorker.request('prepare_legacy', { source: snapshot.file, outputDir, format, config: this.config }, { signal, timeoutMs: this.config.totalTimeoutMs });
    if (result.modified !== true || result.format !== format || result.sourceSha256 !== snapshot.hash ||
        typeof result.paddingBytes !== 'number' || !Number.isSafeInteger(result.paddingBytes) || result.paddingBytes < 1 || result.paddingBytes >= 512) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Invalid legacy container preparation proof.');
    }
    let offset = 0;
    const prefix = createHash('sha256');
    const invalid = () => new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Legacy container preparation changed source data.');
    const preparedHash = await hashArtifact(outputDir, result.artifacts?.source, this.config.maxInputBytes, chunk => {
      aborted(signal);
      const sourceBytes = Math.min(chunk.length, Math.max(0, size - offset));
      prefix.update(chunk.subarray(0, sourceBytes));
      if (chunk.subarray(sourceBytes).some(byte => byte !== 0)) throw invalid();
      offset += chunk.length;
    });
    if (offset !== size + result.paddingBytes || prefix.digest('hex') !== snapshot.hash || preparedHash !== result.preparedSha256) throw invalid();
    const originalName = relative(snapshot.directory, snapshot.file).split(sep).join('/');
    if (await hashArtifact(snapshot.directory, originalName, this.config.maxInputBytes, () => aborted(signal)) !== snapshot.hash) throw invalid();
    const artifactName = result.artifacts?.source;
    protocol(typeof artifactName === 'string' && typeof result.preparedSha256 === 'string');
    const preparation = { schema: 'cfb-tail-padding-1', paddingBytes: result.paddingBytes, sourceSha256: snapshot.hash, preparedSha256: result.preparedSha256 };
    return { ...snapshot, file: join(outputDir, artifactName), hash: result.preparedSha256, containerPreparation: preparation };
  }

  preparationWarnings(preparation?: ContainerPreparation) {
    return preparation ? [`The conversion copy adds ${preparation.paddingBytes} proven-unused CFB tail padding byte(s); every declared stream and the original file remain unchanged.`] : [];
  }

  async prepareOfficeConversion(snapshot: SourceSnapshot, format: string, signal?: AbortSignal): Promise<SourceSnapshot> {
    const prepared = await this.prepareLegacySnapshot(snapshot, format, signal);
    if (format !== 'doc') return prepared;
    const outputDir = join(snapshot.directory, 'prepared-field-visibility');
    await mkdir(outputDir, { mode: 0o700 });
    const result = await this.officeWorker.request('prepare_doc_field_visibility', { source: prepared.file, outputDir, format, config: this.config },
      { signal, timeoutMs: this.config.totalTimeoutMs });
    if (result.modified === false) {
      protocol(!result.artifacts?.source);
      return prepared;
    }
    const { preparedSha256, sourceSha256, fieldVisibilityEdits: recordCount } = result;
    const artifactName = result.artifacts?.source;
    protocol(result.modified === true && sourceSha256 === prepared.hash && typeof artifactName === 'string' &&
      typeof preparedSha256 === 'string' && /^[0-9a-f]{64}$/.test(preparedSha256) && preparedSha256 !== sourceSha256 &&
      typeof recordCount === 'number' && Number.isSafeInteger(recordCount) && recordCount > 0);
    const digest = await hashArtifact(outputDir, artifactName, this.config.maxInputBytes, () => aborted(signal));
    protocol(digest === preparedSha256);
    return { ...prepared, file: join(outputDir, artifactName), hash: preparedSha256, docFieldVisibilityPreparation: {
      schema: DOC_FIELD_VISIBILITY_PREPARATION, sourceSha256, preparedSha256, recordCount,
    } };
  }

  inspectWorker(format: string) {
    if (format === 'pdf') return this.rendererWorker;
    return ['docx', 'pptx', 'xlsx'].includes(format) ? this.workbookWorker : this.officeWorker;
  }

  async inspectOfficeBytes(bytes: Uint8Array, format: string, signal?: AbortSignal, sourceSlides = false) {
    await this.ready;
    const directory = join(this.root, 'jobs', randomUUID());
    await mkdir(directory, { mode: 0o700 });
    try {
      const file = join(directory, `source.${format}`);
      await writeFile(file, bytes, { flag: 'wx', mode: 0o600 });
      const prepared = await this.prepareOfficeConversion({ file, directory, hash: digest(bytes) }, format, signal);
      const worker = this.inspectWorker(format);
      const outputDir = join(directory, 'slide-view');
      const inspection = await worker.request(sourceSlides ? 'prepare_slide_pdf' : 'inspect', {
        source: prepared.file, format, config: this.config, ...(sourceSlides && { outputDir, pageLimit: false }),
      }, { signal, timeoutMs: this.config.totalTimeoutMs });
      const { artifacts, ...metadata } = inspection;
      let preparedBytes: Uint8Array | undefined;
      if (sourceSlides) {
        const map = sourceSlideMap(metadata, format);
        protocol(inspection.sourceSha256 === prepared.hash);
        if (map.hidden.length) {
          preparedBytes = await readArtifact(outputDir, artifacts?.source, this.config.maxInputBytes);
          protocol(digest(preparedBytes) === inspection.preparedSha256);
        } else protocol(!artifacts?.source);
      }
      if (!preparedBytes && (prepared.containerPreparation || prepared.docFieldVisibilityPreparation)) {
        preparedBytes = await readArtifact(directory, relative(directory, prepared.file).split(sep).join('/'), this.config.maxInputBytes);
      }
      return { ...metadata, preparedBytes,
        ...(prepared.docFieldVisibilityPreparation && { docFieldVisibilityPreparation: prepared.docFieldVisibilityPreparation }),
        ...(prepared.containerPreparation && { containerPreparation: prepared.containerPreparation,
          warnings: [...(metadata.warnings ?? []), ...this.preparationWarnings(prepared.containerPreparation)] }) };
    } finally { if (!this.officeWorker.cleanupFailure) await rm(directory, { recursive: true, force: true }); }
  }

  async normalize(snapshot: SourceSnapshot, source: Source, format: string, signal?: AbortSignal,
    boundHealth?: Awaited<ReturnType<HostOfficeFiles['health']>>) {
    const health = boundHealth ?? await this.officeFiles.health('normalize', signal);
    const verify = async (activeSignal?: AbortSignal) => {
      await assertOfficeFileSource(source, snapshot.version, 'normalize', activeSignal);
      await this.officeFiles.assertGeneration('normalize', health.generation, activeSignal);
    };
    const key = fingerprint({ protocol: 2, op: 'normalize', inputPolicy: format === 'doc' ? DOC_FIELD_VISIBILITY_PREPARATION
      : format === 'xls' ? 'biff-chart-sheets-1' : 'native-cfb-1',
      security: this.securityIdentity(source), source: snapshot.hash, format, health });
    const expected = LEGACY[format];
    const destination = expected && join(snapshot.directory, `normalized.${expected}`);
    const hit = destination ? await this.cache.copyArtifact(key, 'normalized.bin', destination, signal) : undefined;
    if (hit) {
      try {
        await verify(signal);
        protocol(hit.normalizedFormat === expected && typeof hit.normalizedSha256 === 'string');
        return { file: destination!, format: expected!, hash: hit.normalizedSha256, manifest: hit };
      } catch (error) {
        await rm(destination!, { force: true });
        throw error;
      }
    }
    const directory = join(this.root, 'jobs', randomUUID());
    await mkdir(directory, { mode: 0o700 });
    const file = join(directory, `source.${format}`);
    let owned = false;
    try {
      if (!await this.linkStaged(snapshot, file)) await copyFile(snapshot.file, file);
      const pending = this.normalizationFlights.run(key, async sharedSignal => {
        owned = true;
        try {
          const found = await this.cache.get(key, ['normalized.bin']);
          if (found) return found;
          if (this.releaseIdlePdf) {
            await this.releaseIdlePdf();
            aborted(sharedSignal);
          }
          const prepared = await this.prepareOfficeConversion({ ...snapshot, file, directory, outputDir: join(directory, 'output') }, format, sharedSignal);
          const inspection = await this.inspectWorker(format).request('inspect', { source: prepared.file, format, config: this.config }, { signal: sharedSignal, timeoutMs: this.config.totalTimeoutMs });
          const normalized = await this.normalizer.normalize(prepared, format, { source, expectedGeneration: health.generation, sourceIdentity: fingerprint(this.securityIdentity(source)), signal: sharedSignal });
          if (normalized.format !== expected) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Normalizer returned the wrong output format.');
          const normalizedName = normalized.file.slice(directory.length + 1).replaceAll('\\', '/');
          const bytes = await readArtifact(directory, normalizedName, this.config.maxArtifactBytes);
          const inspected = await this.inspectWorker(expected!).request('inspect', { source: normalized.file, format: expected, config: this.config }, { signal: sharedSignal, timeoutMs: this.config.totalTimeoutMs });
          const metadata = { ...normalized.manifest, sourceFormat: format, normalizedFormat: expected, sourceSha256: snapshot.hash, sourceVersion: snapshot.version,
            ...(format === 'xls' && inspection.sourceChartSheets?.length && { sourceChartSheets: inspection.sourceChartSheets }),
            normalizedSha256: digest(bytes), normalizerFingerprint: normalized.fingerprint, explicitRecalculation: false,
            warnings: [...new Set([...(inspection.warnings ?? []), ...(inspected.warnings ?? []), ...(normalized.manifest?.warnings ?? []), ...this.preparationWarnings(prepared.containerPreparation)])],
            ...(prepared.containerPreparation && { containerPreparation: prepared.containerPreparation }),
            ...(prepared.docFieldVisibilityPreparation && { docFieldVisibilityPreparation: prepared.docFieldVisibilityPreparation }) };
          const artifacts = { 'normalized.bin': bytes };
          await verify(sharedSignal);
          await this.cache.put(key, metadata, artifacts);
          return { metadata, artifacts };
        } finally { if (!this.officeWorker.cleanupFailure) await rm(directory, { recursive: true, force: true }); }
      }, signal);
      const result = await pending;
      await verify(signal);
      return await this.materializeNormalized(result, snapshot);
    } finally { if (!owned) await rm(directory, { recursive: true, force: true }); }
  }

  async materializeNormalized(value: DerivedArtifact, snapshot: SourceSnapshot) {
    const format = value.metadata.normalizedFormat;
    protocol(typeof format === 'string' && typeof value.metadata.normalizedSha256 === 'string');
    const file = join(snapshot.directory, `normalized.${format}`);
    await writeFile(file, cachedArtifact(value, 'normalized.bin'), { flag: 'wx', mode: 0o600 });
    return { file, format, hash: value.metadata.normalizedSha256, manifest: value.metadata };
  }

  track<T>(work: () => Promise<T>): Promise<T> {
    if (this.closed) return Promise.reject(new DocumentError('FS_ABORTED', 'Document service is closed.'));
    const promise = work().catch(error => {
      if (error?.name === 'AbortError') throw abortError();
      if (/^(FS_|DOCUMENT_)/.test(error?.code ?? '') || error instanceof DocumentError || error instanceof TypeError) throw error;
      if (error instanceof RangeError || error?.code === 'ERR_STRING_TOO_LONG') {
        const allocation = error.code === 'ERR_STRING_TOO_LONG'
          || /^(?:Invalid string length|Array buffer allocation failed|Invalid array(?: buffer)? length|Maximum call stack size exceeded)/u.test(error.message);
        const mapped = allocation
          ? new DocumentError('DOCUMENT_TOO_LARGE', 'The selected content is too large to assemble in memory as one result.', { stage: 'document', reason: 'result-allocation-failed' })
          : new DocumentError('DOCUMENT_INTERNAL', 'Document processing failed on an internal range check; the same call fails again.', { stage: 'document', reason: 'internal-range-error' });
        Object.defineProperty(mapped, 'cause', { value: error, configurable: true, writable: true });
        throw mapped;
      }
      throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Document processing could not access its source or private artifacts; verify filesystem access and retry.', { retryable: true });
    });
    this.operations.add(promise);
    promise.finally(() => this.operations.delete(promise)).catch(() => {});
    return promise;
  }

  pdfTextProjectionPolicy() {
    return pdfProjectionPolicy(this.config);
  }

  async pdfTextHealth(signal?: AbortSignal, recoveryMode = currentRecoveryMode(this.config.recoveryMode)): Promise<WorkerResult> {
    const worker = this.pdfTextWorker;
    const policy = fingerprint([this.pdfTextProjectionPolicy(), pdfStructurePolicy(this.config), recoveryMode, RECOVERY_POLICY_VERSION]);
    const generation = worker.generation ?? 0;
    const previous = this.nativeHealth.get(recoveryMode);
    if (previous?.generation === generation && previous.policy === policy) return previous.result;
    return this.nativeHealthFlights.run(`${generation}:${policy}`, async sharedSignal => {
      const result = await worker.request('health', { format: 'pdf', backend: 'pdf-text', recoveryMode,
        config: { ...pdfStructurePolicy(this.config), readMaxLineLength: this.config.readMaxLineLength } },
      { signal: sharedSignal, timeoutMs: this.config.totalTimeoutMs });
      protocol(typeof result.pdfTextFingerprint === 'string' && result.pdfTextFingerprint.length > 0);
      protocol(fingerprint(result.projectionPolicy) === fingerprint(this.pdfTextProjectionPolicy()));
      this.nativeHealth.set(recoveryMode, { generation: worker.generation ?? 0, policy, result });
      return result;
    }, signal);
  }

  async derivePdfDocumentText(args: ServiceArgs): Promise<DerivedArtifact> {
    return derivePdfDocumentTextImpl(this, args);
  }

  async renderEbookAsset(image: Buffer, dependencies: Record<string, Buffer>, signal?: AbortSignal) {
    const combined = this.combinedSignal(signal);
    return this.ebookJobs.run(() => renderEbookImage(image, dependencies, this.config, combined), combined);
  }
  async encodeAttachmentImage(image: Buffer, mediaType: import('@deepseek-ai/dsh-attachment').ImageMediaType, signal?: AbortSignal) {
    const combined = this.combinedSignal(signal);
    return this.ebookJobs.run(() => renderEbookImage(image, {}, this.config, combined, mediaType), combined);
  }
  async workbookInventory(source: Source, format: string, expectedHash: string, parserFingerprint?: string,
    signal?: AbortSignal, worksheetProbe?: import('./view/worksheet-reference.js').WorksheetProbe) {
    signal = this.combinedSignal(signal);
    const snapshot = await this.snapshot(source, format, signal);
    try {
      const sourceChanged = () => new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during workbook inventory; read it again.', { retryable: true });
      if (snapshot.hash !== expectedHash) throw sourceChanged();
      const normalization = format === 'xls' ? await this.officeFiles.health('normalize', signal) : undefined;
      const normalized = normalization ? await this.normalize(snapshot, source, format, signal, normalization) : undefined;
      const result = await this.workbookWorker.request('workbook_inventory', {
        source: normalized?.file ?? snapshot.file, format: 'xlsx', parserFingerprint, config: this.config, worksheetProbe,
      }, { signal, timeoutMs: this.config.totalTimeoutMs });
      const { sheetNames } = result;
      protocol(result.format === 'xlsx' && Array.isArray(sheetNames) && sheetNames.length > 0
        && sheetNames.every(name => typeof name === 'string' && name.length > 0)
        && new Set(sheetNames.map(name => name.toUpperCase())).size === sheetNames.length);
      if (parserFingerprint && result.parserFingerprint !== parserFingerprint) {
        throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'Workbook parser changed during inventory; read the source again.', { retryable: true });
      }
      aborted(signal);
      const current = await source.stat(signal);
      if (!current || current.version !== snapshot.version) throw sourceChanged();
      if (normalization) await this.officeFiles.assertGeneration('normalize', normalization.generation, signal);
      const { selections } = result;
      if (worksheetProbe) {
        protocol(Array.isArray(selections) && selections.length === worksheetProbe.references.length
          && selections.every((item, i) => {
            const ref = worksheetProbe.references[i]!;
            return item && typeof item.sheet === 'string' && sheetNames.includes(item.sheet)
              && (ref.sheet === undefined || item.sheet === ref.sheet)
              && (!worksheetProbe.index || item.sheet === sheetNames[worksheetProbe.index - 1])
              && (ref.axis ? typeof item.range === 'string' : ref.range === item.range);
          }));
      }
      return { sheetNames, selections };
    } finally {
      if (!this.workbookWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
    }
  }
  derive(op: 'parse', args: ServiceArgs, options?: ParseOptions): Promise<DerivedArtifact>;
  derive(op: 'render_page', args: ServiceArgs): Promise<PageRenderResult>;
  async derive(op: 'parse' | 'render_page', args: ServiceArgs, options?: ParseOptions): Promise<DerivedArtifact | PageRenderResult> {
    const { source, format, page, slidePages } = args;
    const recoveryMode = op === 'parse' ? args.recoveryMode ?? currentRecoveryMode(this.config.recoveryMode) : 'strict';
    if (slidePages !== undefined && (op !== 'parse' || !isPresentation(format) || page !== undefined)) {
      throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'A selected slide set requires a presentation parse.', { stage: 'parse' });
    }
    if (isEbook(format) && (op !== 'parse' || page !== undefined)) throw new DocumentError('DOCUMENT_PAGE_TEXT_UNAVAILABLE', 'Ebooks use reading order and line windows, without fixed physical pages. Omit pages and use lines or limit.');
    const signal = this.combinedSignal(args.signal);
    const worker = op === 'render_page' ? this.rendererWorker : isWorkbook(format) ? this.workbookWorker : this.officeWorker;
    await this.ready;
    const selection = op === 'parse' ? normalizeSelection(format, args.selection ?? args, this.config) : undefined;
    const allWorksheets = options?.allWorksheets;
    if (allWorksheets && (!selection || selection.sheet || !options.forPublication)) {
      throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'All-sheet extraction requires a workbook without a sheet selector.');
    }
    if (op === 'render_page' && page !== undefined && (!Number.isSafeInteger(page) || page < 1)) throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', 'page must be a positive integer.');
    const snapshot = await this.snapshot(source, format, signal);
    let owned = false;
    try {
      const jobConfig = op === 'render_page' ? pageImageConfig(this.config, args) : { ...this.config, recoveryMode };
      const semanticOptions = op === 'parse'
        ? { recoveryMode, recoveryPolicyVersion: RECOVERY_POLICY_VERSION,
          ...(isWorkbook(format) ? { workbookSchema: 1, selection, allWorksheets } : {}), readMaxLineLength: jobConfig.readMaxLineLength,
          ...(isPresentation(format) ? { ...(slidePages && { slidePages }), embeddedDepth: source.embedding?.depth ?? 0,
            maxEmbeddedDepth: jobConfig.maxEmbeddedDepth,
            maxDocumentPages: jobConfig.maxDocumentPages, maxArtifactBytes: jobConfig.maxArtifactBytes,
            maxImageBytes: jobConfig.maxImageBytes, maxImagePixels: jobConfig.maxImagePixels } : {}) }
        : { renderDpi: jobConfig.renderDpi, maxImageBytes: jobConfig.maxImageBytes, maxImagePixels: jobConfig.maxImagePixels };
      const normalization = op === 'parse' && LEGACY[format] ? await this.officeFiles.health('normalize', signal) : undefined;
      const identity = { protocol: 2, security: this.securityIdentity(source), source: snapshot.hash, op, format, page: page ?? null, options: semanticOptions,
        ...(args.crop ? { crop: args.crop } : {}),
        ...(normalization && { officeGeneration: normalization.generation }),
        ...(args.expectedPageCount !== undefined && { expectedPageCount: args.expectedPageCount }),
        ...(args.derivation ? { derivation: args.derivation } : {}) };
      const pending = this.flights.run(fingerprint({ ...identity, forPublication: options?.forPublication === true }), async sharedSignal => {
        owned = true;
        try {
          const normalized = normalization ? await this.normalize(snapshot, source, format, sharedSignal, normalization) : null;
          const effectiveFormat = normalized?.format ?? format;
          const boundParser = op === 'parse' ? args.parserFingerprint : undefined;
          const health: WorkerResult = isEbook(effectiveFormat) && (!options?.forPublication || !boundParser) ? await ebookHealth(jobConfig)
            : boundParser ? { parseFingerprint: boundParser, workbookFingerprint: boundParser }
            : await worker.request('health', { config: jobConfig, format: effectiveFormat, recoveryMode, ...(op === 'render_page' ? { backend: 'rasterize' } : {}) }, { signal: sharedSignal, timeoutMs: this.config.totalTimeoutMs });
          const backendFingerprint = op === 'parse' ? effectiveFormat === 'xlsx' ? health.workbookFingerprint : health.parseFingerprint : health.renderFingerprint;
          if (typeof backendFingerprint !== 'string' || !backendFingerprint) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker did not report a backend fingerprint.');
          const key = fingerprint({ ...identity, backendFingerprint, ...(normalized ? { normalizedSha256: normalized.hash, normalizerFingerprint: normalized.manifest.normalizerFingerprint } : {}) });
          const hit = !options?.forPublication && await this.cache.get(key, op === 'parse' ? undefined : ['page.png']);
          aborted(sharedSignal);
          if (hit) return hit;
          if (op === 'parse' && this.releaseIdlePdf) {
            await this.releaseIdlePdf();
            aborted(sharedSignal);
          }
          const timeoutMs = this.config.totalTimeoutMs;
          const result = isEbook(effectiveFormat)
            ? await this.ebookJobs.run(() => readEbook(snapshot.file, snapshot.outputDir!, effectiveFormat, jobConfig, sharedSignal, args.parserFingerprint, this.ebookThread, options?.forPublication), sharedSignal)
            : await worker.request(op, {
            source: normalized?.file ?? snapshot.file, outputDir: snapshot.outputDir, format: effectiveFormat,
            ...(selection ? { selection, allWorksheets } : {}), ...(effectiveFormat === 'xlsx' ? { valueOrigin: normalized ? 'normalized-file' : 'source-file' } : {}),
            ...(format === 'ppt' && normalized && { originalPpt: { file: snapshot.file, sha256: snapshot.hash } }),
            ...(effectiveFormat === 'pptx' && source.embedding && { embeddedDepth: source.embedding.depth }),
            ...(page === undefined ? {} : { page }), ...(slidePages && { slidePages }), config: jobConfig, recoveryMode,
            ...(op === 'parse' && args.parserFingerprint ? { parserFingerprint: args.parserFingerprint } : {}),
            ...(op === 'render_page' ? { renderFingerprint: backendFingerprint, crop: args.crop, expectedPageCount: args.expectedPageCount } : {}),
          }, { signal: sharedSignal, timeoutMs });
          aborted(sharedSignal);
          if ((op === 'parse' ? result.parserFingerprint : result.renderFingerprint) !== backendFingerprint) {
            throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'Document backend changed during processing; read the source again.', { retryable: true });
          }
          if (op === 'render_page' && (health.backend === 'pdf-renderer' || result.sourceSha256 !== undefined)) {
            protocol(result.sourceSha256 === snapshot.hash);
          }
          if (op === 'render_page' && args.expectedPageCount !== undefined && result.pageCount !== args.expectedPageCount) throw slideMappingError();
          const artifacts: Record<string, Buffer> = {};
          if (op === 'parse') {
            artifacts['document.json'] = await readArtifact(snapshot.outputDir, result.artifacts?.document, this.config.maxArtifactBytes);
            if (effectiveFormat !== 'xlsx') {
              artifacts['view.txt'] = await readArtifact(snapshot.outputDir, result.artifacts?.view, this.config.maxArtifactBytes);
              artifacts['line-index.json'] = await readArtifact(snapshot.outputDir, result.artifacts?.index, this.config.maxArtifactBytes);
            }
            if (result.artifacts?.compatibilityAudit) artifacts['compatibility-audit.json'] = await readArtifact(snapshot.outputDir, result.artifacts.compatibilityAudit, this.config.maxArtifactBytes);
            if (isEbook(effectiveFormat)) {
              protocol(result.sourceSha256 === snapshot.hash);
              artifacts[EBOOK_SOURCES] = await readArtifact(snapshot.outputDir, result.artifacts?.sources, jobConfig.maxArtifactBytes);
              const manifest = await readArtifact(snapshot.outputDir, result.artifacts?.images, jobConfig.maxArtifactBytes);
              const { size } = await lstat(snapshot.file);
              let sourceBytes: Buffer | undefined;
              const snapshotBytes = async () => sourceBytes ??= await readFile(snapshot.file, { signal: sharedSignal });
              Object.assign(artifacts, await loadEbookAssets(manifest, name => readArtifact(snapshot.outputDir!, name, ebookAssetByteLimit(name, jobConfig)), jobConfig,
                { size, format: effectiveFormat, snapshotBytes: options?.forPublication ? snapshotBytes : undefined }));
            }
          } else artifacts['page.png'] = await readArtifact(snapshot.outputDir, result.artifacts?.image, this.config.maxImageBytes);
          const { document, pictures: pictureCount } = validateResult(op, result, artifacts, jobConfig, effectiveFormat, page, slidePages);
          if (document !== undefined) keepDecodedStructure(artifacts['document.json']!, document);
          let pictureWarnings: string[] = [];
          if ((effectiveFormat === 'pptx' || effectiveFormat === 'xlsx') && op === 'parse') {
            let remaining = jobConfig.maxArtifactBytes - Object.values(artifacts).reduce((sum, bytes) => sum + bytes.length, 0);
            if (remaining < 0) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Document text and source artifacts exceed their total byte budget.');
            if (result.artifacts?.embeddedDocuments !== undefined) {
              const unitCap = effectiveFormat === 'xlsx'
                ? Math.max(1, ((document as import('./grid-types.js').WorkbookIR | undefined)?.sheets?.length ?? 1))
                : result.pageCount!;
              const embedded = await loadEmbeddedOfficeArtifacts(snapshot.outputDir!, result.artifacts.embeddedDocuments, remaining,
                unitCap, effectiveFormat === 'pptx' ? result.selectedSlides : undefined, sharedSignal, jobConfig.maxInputBytes);
              Object.assign(artifacts, embedded);
              remaining -= Object.values(embedded).reduce((sum, bytes) => sum + bytes.length, 0);
            }
            if (effectiveFormat === 'xlsx' && result.artifacts?.workbookImages !== undefined) {
              const wbImages = await loadWorkbookImageArtifacts(snapshot.outputDir!, result.artifacts.workbookImages, remaining, jobConfig, sharedSignal);
              Object.assign(artifacts, wbImages);
              remaining -= Object.values(wbImages).reduce((sum, bytes) => sum + bytes.length, 0);
            }
            if (effectiveFormat === 'pptx' && (pictureCount || result.artifacts?.pictures !== undefined)) {
              const pictures = await loadPictureArtifacts(snapshot.outputDir, result.artifacts?.pictures, pictureCount ?? 0, remaining, jobConfig, sharedSignal);
              Object.assign(artifacts, pictures.files);
              pictureWarnings = pictures.warnings;
            }
          }
          aborted(sharedSignal);
          const metadata: ParseMetadata = { ...result, derivedId: key, sourceFormat: format, sourceVersion: snapshot.version,
            ...(selection ? { selection } : {}), ...(normalized ? { normalization: normalized.manifest } : {}) };
          if (pictureWarnings.length || normalized?.manifest.containerPreparation) metadata.warnings = [...(metadata.warnings ?? []), ...pictureWarnings, ...this.preparationWarnings(normalized?.manifest.containerPreparation)];
          delete metadata.artifacts;
          if (!options?.forPublication) await this.cache.put(key, metadata, artifacts);
          return { metadata, artifacts };
        } finally {
          if (!worker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
        }
      }, signal);
      pending.catch(() => {});
      if (!owned) await rm(snapshot.directory, { recursive: true, force: true });
      const value = await pending;
      aborted(signal);
      const current = await source.stat(signal);
      if (!current || current.version !== snapshot.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during document processing; read it again.', { retryable: true });
      if (normalization) await this.officeFiles.assertGeneration('normalize', normalization.generation, signal);
      return op === 'render_page' ? renderedImage(value, true) : value;
    } finally {
      if (!owned) await rm(snapshot.directory, { recursive: true, force: true });
    }
  }

  async renderOffice(args: ServiceArgs): Promise<PageRenderResult> {
    return renderOfficeImpl(this, args);
  }

  async renderPdfPages(args: ServiceArgs & { pages: PageSelection }): Promise<RenderBatchResult> {
    return renderPdfPagesImpl(this, args);
  }

  async renderOfficePages(args: ServiceArgs & { pages: PageSelection }): Promise<RenderBatchResult> {
    return renderOfficePagesImpl(this, args);
  }

  async renderWorksheetAreas(args: ServiceArgs): Promise<RenderBatchResult> {
    return renderWorksheetAreasImpl(this, args);
  }

  async renderRange(args: ServiceArgs): Promise<RenderResult> {
    return renderRangeImpl(this, args);
  }

  close() {
    if (this.closing) return this.closing;
    this.closed = true;
    this.closing = (async () => {
      this.controller.abort();
      this.verifiedSources.clear();
      await this.flights.close();
      await this.resources.close();
      await this.normalizationFlights.close();
      await this.nativeHealthFlights.close();
      await this.officePdf.dispose?.();
      await this.wordReader.dispose();
      await this.ebookThread.dispose();
      for (const worker of new Set([this.officeWorker, this.workbookWorker, this.rendererWorker, this.nativeWorker].filter((value): value is WorkerClient => !!value))) await worker.dispose();
      await Promise.allSettled([...this.operations]);
      await this.ready;
      await rm(this.root, { recursive: true, force: true });
    })();
    return this.closing;
  }
  dispose() { return this.close(); }
  async retire(): Promise<void> {
    while (this.operations.size) await Promise.allSettled([...this.operations]);
    await this.close();
  }
}
