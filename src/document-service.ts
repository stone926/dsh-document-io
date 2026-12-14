import { isOpenPages, resolvePages, type PageSelection } from './view/pages.js';
import type { DocumentConfig, PartialDocumentConfig, Source, SourceSnapshot, ServiceArgs, ServiceDependencies, ParseMetadata, DerivedArtifact, RenderResult, RenderBatchResult, ContainerPreparation, PageRenderResult } from './service-types.js';
import { DOC_FIELD_VISIBILITY_PREPARATION } from './service-types.js';
import type { WorkerClient, WorkerResult } from './worker-types.js';
import { OfficeHost, officeFingerprint as fingerprint } from './office-host.js';
import { assertOfficeFileSource, HostOfficeFiles } from './host-office-files.js';
function protocol(condition: unknown): asserts condition {
  if (!condition) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker produced an invalid or incomplete document artifact.');
}
function cachedArtifact(value: DerivedArtifact, name: string): Buffer {
  const bytes = value.artifacts[name];
  protocol(Buffer.isBuffer(bytes));
  return bytes;
}
function renderedImage(value: DerivedArtifact, pageRequired: true): PageRenderResult;
function renderedImage(value: DerivedArtifact, pageRequired: false): RenderResult;
function renderedImage(value: DerivedArtifact, pageRequired: boolean): RenderResult {
  const meta = value.metadata;
  protocol(typeof meta.width === 'number' && Number.isSafeInteger(meta.width) && meta.width > 0 && typeof meta.height === 'number' && Number.isSafeInteger(meta.height) && meta.height > 0);
  const result: RenderResult = { ...meta, page: typeof meta.page === 'number' ? meta.page : undefined, pageCount: typeof meta.pageCount === 'number' ? meta.pageCount : undefined,
    pageKind: typeof meta.pageKind === 'string' ? meta.pageKind : undefined, width: meta.width, height: meta.height, renderId: meta.derivedId, image: Buffer.from(cachedArtifact(value, 'page.png')) };
  if (pageRequired) protocol(typeof result.pageCount === 'number' && typeof result.page === 'number' && typeof result.renderer === 'string' && typeof result.renderFingerprint === 'string');
  return result;
}
function record(value: unknown): value is Record<string, unknown> { return !!value && typeof value === 'object' && !Array.isArray(value); }
import { createHash, randomUUID } from 'node:crypto';
import { mkdir, open, rm, writeFile, copyFile, readFile, link, lstat } from 'node:fs/promises';
import { join, resolve, relative, sep } from 'node:path';
import { workspacePaths, prepareWorkspaceCache } from './paths.js';
import { ArtifactCache, SingleFlight, hashArtifact, readArtifact, readArtifactsWithin } from './cache.js';
import { PdfWorker, sharePdfWorkers } from './pdf-worker-client.js';
import { pdfProjectionPolicy, pdfStructurePolicy } from './pdf-native-policy.js';
import { OfficeWorker } from './office-worker-client.js';
import { DocumentError, aborted, abortError } from './errors.js';
import { validateResult } from './validate-result.js';
import { loadPictureArtifacts } from './picture-resources.js';
import { OfficePdfAdapter } from './office-pdf-adapter.js';
import { OfficeNormalizer } from './office-normalizer.js';
import { OfficeRangeRenderer } from './office-range-renderer.js';
import { prepareWorksheetRaster } from './worksheet-range-input.js';
import { WORKSHEET_REVEAL_SCHEMA } from './worksheet-reveal.js';
import { sourceSlideMap, slideMappingError } from './office-slide-map.js';
import { paintOfficeSlide, paintOfficeSlides } from './office-slide-renderer.js';
import { convertOfficeDocument } from './office-conversion.js';
import type { OfficeConversionResult } from './office-export.js';
import { normalizeSelection } from './selection.js';
import { DocumentResources } from './document-resources.js';
import { InputSnapshots } from './input-snapshots.js';
import { ReaderThread } from './reader-thread.js';
import { EBOOK_SOURCES } from './ebook-packing.js';
import { ebookHealth, readEbook, renderEbookImage, detectEbookFormat } from './ebook-reader.js';
import { isDocumentFormat, isEbook, isPresentation, isWorkbook, type OfficeConversionExportFormat, type OfficeFormat, type PresentationFormat } from './document-formats.js';
import { loadEbookAssets, ebookAssetByteLimit } from './ebook-assets.js';
import { createReadStream } from 'node:fs';
import { XlsxReader } from './xlsx-reader.js';
import { WordReader } from './word-reader.js';
import type { WordReaderClient } from './word-reader-types.js';
import { detectZipDocument } from './xlsx-package.js';
import { detectCfbDocument, hasCfbSignature } from './cfb-directory.js';
import { NodeDocumentJobs } from './node-document-jobs.js';
import { DEFAULT_CONFIG, resolveConfig } from './config.js';
import { keepDecodedStructure } from './decoded-structure.js';
import { loadEmbeddedOfficeArtifacts } from './embedded-office-artifacts.js';
import { loadWorkbookImageArtifacts } from './xlsx-rich-images.js';
import { currentRecoveryMode, RECOVERY_POLICY_VERSION } from './recovery-policy.js';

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

function pageImageConfig(config: DocumentConfig, { dpi, imageLimits, maxImages, maxTotalImageBytes, modelRead }: ServiceArgs) {
  const capped = (value: number, limit?: number) => typeof limit === 'number' && Number.isFinite(limit) ? Math.min(value, limit) : value;
  const baseMaxImages = modelRead ? config.maxReadImages : (typeof maxImages === 'number' ? Math.min(config.maxDocumentPages, maxImages) : config.maxReadImages);
  const baseMaxBytes = modelRead ? config.maxReadImageBytes : (typeof maxTotalImageBytes === 'number' ? Math.min(config.maxArtifactBytes, maxTotalImageBytes) : config.maxReadImageBytes);
  return { ...config, renderDpi: dpi ?? config.renderDpi,
    maxReadImages: capped(capped(baseMaxImages, maxImages), imageLimits?.maxImagesPerMessage),
    maxReadImageBytes: capped(capped(baseMaxBytes, maxTotalImageBytes), imageLimits?.maxMessageImageBytes),
    maxImageBytes: capped(capped(config.maxImageBytes, imageLimits?.maxImageBytes), imageLimits?.maxMessageImageBytes),
    maxImagePixels: capped(config.maxImagePixels, imageLimits?.maxImagePixels),
    maxImageDimension: capped(config.maxImageDimension, imageLimits?.maxImageDimension) };
}

function officeImageWarnings(format: string, missingFonts: string[], operation: string) {
  const missingSummary = missingFonts.length
    ? `${missingFonts.slice(0, 12).join(', ')}${missingFonts.length > 12 ? ` (+${missingFonts.length - 12} more)` : ''}` : '';
  return [
    ...(missingSummary ? [`${operation} reports missing fonts (${missingSummary}); layout may differ.`] : []),
    ...(LEGACY[format] ? ['Binary Office font coverage is unknown, including when missingFonts is empty.'] : []),
    ...(isWorkbook(format) ? ['Print/export view may omit non-printing cells. Formula rendering is engine-loaded and may differ from saved cached values. Cell/sheet-to-page mapping is unavailable.'] : []),
  ];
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
    this.rangeRenderer = dependencies.rangeRenderer || new OfficeRangeRenderer({ host: this.officeHost, enabled: this.config.enableWorksheetRangeImages,
      maxInputBytes: this.config.maxInputBytes, maxOutputBytes: this.config.maxImageBytes,
      maxReadImages: this.config.maxReadImages, maxReadImageBytes: this.config.maxReadImageBytes,
      maxImagePixels: this.config.maxImagePixels,
      maxImageDimension: this.config.maxImageDimension, renderDpi: this.config.renderDpi, maxRangeCells: this.config.maxRangeCells });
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
    const result = await this.officeWorker.request('prepare_legacy', { source: snapshot.file, outputDir, format, config: this.config }, { signal, timeoutMs: this.config.metadataTimeoutMs });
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
      { signal, timeoutMs: this.config.metadataTimeoutMs });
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
      }, { signal, timeoutMs: this.config.metadataTimeoutMs });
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
          const inspection = await this.inspectWorker(format).request('inspect', { source: prepared.file, format, config: this.config }, { signal: sharedSignal, timeoutMs: this.config.metadataTimeoutMs });
          const normalized = await this.normalizer.normalize(prepared, format, { source, expectedGeneration: health.generation, sourceIdentity: fingerprint(this.securityIdentity(source)), signal: sharedSignal });
          if (normalized.format !== expected) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Normalizer returned the wrong output format.');
          const normalizedName = normalized.file.slice(directory.length + 1).replaceAll('\\', '/');
          const bytes = await readArtifact(directory, normalizedName, this.config.maxArtifactBytes);
          const inspected = await this.inspectWorker(expected!).request('inspect', { source: normalized.file, format: expected, config: this.config }, { signal: sharedSignal, timeoutMs: this.config.metadataTimeoutMs });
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
      throw new DocumentError('DOCUMENT_STORAGE_UNAVAILABLE', 'Document processing could not access its source or private artifacts; verify access and run doctor.', { retryable: true });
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
        config: { ...pdfStructurePolicy(this.config), pdfGlyphRunMin: this.config.pdfGlyphRunMin, readMaxLineLength: this.config.readMaxLineLength, lineWidth: this.config.lineWidth } },
      { signal: sharedSignal, timeoutMs: this.config.metadataTimeoutMs });
      protocol(typeof result.pdfTextFingerprint === 'string' && result.pdfTextFingerprint.length > 0);
      protocol(fingerprint(result.projectionPolicy) === fingerprint(this.pdfTextProjectionPolicy()));
      this.nativeHealth.set(recoveryMode, { generation: worker.generation ?? 0, policy, result });
      return result;
    }, signal);
  }

  private pdfPageFromDocument(document: DerivedArtifact, page: number, config: DocumentConfig): DerivedArtifact {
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

  async derivePdfDocumentText(args: ServiceArgs): Promise<DerivedArtifact> {
    const recoveryMode = args.recoveryMode ?? currentRecoveryMode(this.config.recoveryMode);
    const config = { ...this.config, recoveryMode };
    if (args.format !== 'pdf') throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Native PDF text requires a PDF source.');
    if (args.page !== undefined && (!Number.isSafeInteger(args.page) || args.page < 1)) throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', 'page must be a positive integer.');
    const signal = this.combinedSignal(args.signal);
    const worker = this.pdfTextWorker;
    await this.ready;
    const snapshot = await this.snapshot(args.source, 'pdf', signal);
    let owned = false;
    try {
      const health = await this.pdfTextHealth(signal, recoveryMode);
      if (args.parserFingerprint && args.parserFingerprint !== health.pdfTextFingerprint) throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'The fixed PDF text backend changed; read the original source again.', { retryable: true });
      const identity = { protocol: 3, representation: 'pdf-document-text-v1', security: this.securityIdentity(args.source),
        recoveryMode, recoveryPolicyVersion: RECOVERY_POLICY_VERSION,
        source: snapshot.hash, backendFingerprint: health.pdfTextFingerprint, textPolicy: health.textPolicy,
        projectionPolicy: this.pdfTextProjectionPolicy(), selection: args.page === undefined ? { kind: 'all' } : { kind: 'pages', pages: [args.page] } };
      const key = fingerprint(identity);
      const pending = this.flights.run(key, async sharedSignal => {
        owned = true;
        try {
          const hit = await this.cache.get(key, undefined, entry => {
            const bytes = Object.values(entry.sizes).reduce((sum, size) => sum + size, 0);
            if (args.page === undefined && Number(entry.metadata.pageCount) > this.config.maxDocumentPages ||
              bytes > this.config.maxArtifactBytes || (entry.sizes['reading.txt'] ?? 0) > this.config.maxViewBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Cached complete PDF text exceeds the current processing budget.');
          });
          aborted(sharedSignal);
          if (hit) {
            validateResult(args.page === undefined ? 'pdf_text_document' : 'pdf_text_page', hit.metadata, hit.artifacts, config, 'pdf', args.page);
            return hit;
          }
          if (args.page !== undefined) {
            const complete = await this.cache.get(fingerprint({ ...identity, selection: { kind: 'all' } }));
            if (complete) {
              const selected = this.pdfPageFromDocument(complete, args.page, config);
              selected.metadata.derivedId = key;
              const current = await args.source.stat(sharedSignal);
              if (!current || current.version !== snapshot.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during PDF selection; read it again.', { retryable: true });
              aborted(sharedSignal);
              await this.cache.put(key, selected.metadata, selected.artifacts);
              return selected;
            }
          }
          const op = args.page === undefined ? 'pdf_text_document' : 'pdf_text_page';
          const result = await worker.request(op, { source: snapshot.file, outputDir: snapshot.outputDir, format: 'pdf', parserFingerprint: health.pdfTextFingerprint, recoveryMode,
            ...(args.page === undefined ? {} : { page: args.page }), config: { maxInputBytes: this.config.maxInputBytes,
              ...pdfStructurePolicy(config), pdfGlyphRunMin: config.pdfGlyphRunMin, pdfMaxWorkers: config.pdfMaxWorkers, pdfPagesPerWorker: config.pdfPagesPerWorker,
              maxXmlTextChars: config.maxXmlTextChars,
              maxDocumentPages: this.config.maxDocumentPages, maxArtifactBytes: this.config.maxArtifactBytes, maxViewBytes: this.config.maxViewBytes,
              readMaxLineLength: this.config.readMaxLineLength, lineWidth: this.config.lineWidth } },
          { signal: sharedSignal, timeoutMs: this.config.pdfTextTimeoutMs });
          aborted(sharedSignal);
          if (result.parserFingerprint !== health.pdfTextFingerprint) throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'PDF text backend changed during processing; read the source again.', { retryable: true });
          protocol(result.sourceSha256 === snapshot.hash);
          if (record(health.textPolicy) && health.textPolicy.puaPolicy !== undefined) protocol(fingerprint(result.textPolicy) === fingerprint(health.textPolicy));
          const names: Record<string, string> = { view: 'reading.txt', raw: 'raw.json', pageIndex: 'page-index.json', sourceMap: 'source-map.json', diagnostics: 'diagnostics.json', manifest: 'manifest.json' };
          const artifacts = await readArtifactsWithin(snapshot.outputDir!, Object.entries(names).map(([role, name]) => ({
            name, filename: result.artifacts?.[role], maxBytes: role === 'view' ? this.config.maxViewBytes : this.config.maxArtifactBytes,
          })), this.config.maxArtifactBytes, 'PDF text artifacts');
          validateResult(op, result, artifacts, config, 'pdf', args.page);
          protocol(fingerprint(result.projectionPolicy) === fingerprint(this.pdfTextProjectionPolicy()));
          const current = await args.source.stat(sharedSignal);
          if (!current || current.version !== snapshot.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during PDF extraction; read it again.', { retryable: true });
          aborted(sharedSignal);
          const metadata: ParseMetadata = { ...result, derivedId: key, sourceFormat: 'pdf', sourceVersion: snapshot.version };
          delete metadata.artifacts;
          await this.cache.put(key, metadata, artifacts);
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
      }, { signal, timeoutMs: worksheetProbe ? this.config.parseTimeoutMs : this.config.metadataTimeoutMs });
      const { sheetNames } = result;
      protocol(result.format === 'xlsx' && Array.isArray(sheetNames) && sheetNames.length > 0
        && sheetNames.length <= (this.config.maxWorkbookSheets ?? DEFAULT_CONFIG.maxWorkbookSheets)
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
            maxDocumentPages: jobConfig.maxDocumentPages, maxViewBytes: jobConfig.maxViewBytes, maxArtifactBytes: jobConfig.maxArtifactBytes,
            maxImageBytes: jobConfig.maxImageBytes, maxImagePixels: jobConfig.maxImagePixels, maxImageDimension: jobConfig.maxImageDimension } : {}) }
        : { renderDpi: jobConfig.renderDpi, maxImageBytes: jobConfig.maxImageBytes, maxImagePixels: jobConfig.maxImagePixels, maxImageDimension: jobConfig.maxImageDimension };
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
            : await worker.request('health', { config: jobConfig, format: effectiveFormat, recoveryMode, ...(op === 'render_page' ? { backend: 'rasterize' } : {}) }, { signal: sharedSignal, timeoutMs: this.config.metadataTimeoutMs });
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
          const timeoutMs = op === 'parse' ? this.config.parseTimeoutMs : format === 'pdf' ? this.config.pdfPageRenderTimeoutMs : this.config.officeRenderTimeoutMs;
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
              artifacts['view.txt'] = await readArtifact(snapshot.outputDir, result.artifacts?.view, this.config.maxViewBytes);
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

  private async renderOfficeSlide(args: ServiceArgs, format: PresentationFormat, signal: AbortSignal) {
    const { source, page } = args;
    const config = pageImageConfig(this.config, args);
    const limits = { dpi: config.renderDpi, maxPixels: config.maxImagePixels,
      maxDimension: config.maxImageDimension, maxBytes: config.maxImageBytes };
    const binding = await this.officeHost.bind('renderImages', signal);
    const snapshot = await this.snapshot(source, format, signal);
    const renderFingerprint = fingerprint(['office-direct-slide-1', binding.fingerprint, limits]);
    const key = fingerprint({ purpose: renderFingerprint, security: this.securityIdentity(source), source: snapshot.hash, format, page });
    let owned = false;
    try {
      const value = await this.flights.run(key, async sharedSignal => {
        owned = true;
        try {
          const hit = await this.cache.get(key, ['page.png']);
          if (hit) return hit;
          const painted = await paintOfficeSlide({ host: this.officeHost, binding, snapshot, format, page,
            ...limits, maxInputBytes: config.maxInputBytes, signal: sharedSignal,
            validate: (bytes, extension, active, sourceSlides) => this.inspectOfficeBytes(bytes, extension, active, sourceSlides) });
          const metadata: ParseMetadata = { derivedId: key, renderFingerprint, renderer: 'dsh-office-kit-slide',
            backend: 'dsh-office-kit', generation: binding.generation, format, sourceFormat: format, sourceVersion: snapshot.version,
            page: painted.page, pageCount: painted.count, pageKind: 'slide', mapping: 'source-order-and-render-count-verified',
            sourceSlideHidden: painted.hidden, width: painted.width, height: painted.height, dpi: limits.dpi,
            missingFonts: painted.missingFonts,
            warnings: [...painted.warnings, ...officeImageWarnings(format, painted.missingFonts, 'Office slide renderer')] };
          const artifacts = { 'page.png': painted.image };
          await this.cache.put(key, metadata, artifacts);
          return { metadata, artifacts };
        } finally { if (!this.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true }); }
      }, signal);
      await assertOfficeFileSource(source, snapshot.version, 'rasterize', signal);
      await this.officeHost.assertCurrent(binding, signal);
      return renderedImage(value, true);
    } finally {
      if (!owned && !this.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
    }
  }

  async renderOffice(args: ServiceArgs): Promise<PageRenderResult> {
    const { source, format, page } = args;
    if (isEbook(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Ebooks provide structural text reading; fixed page image rendering is unavailable.');
    if (!isDocumentFormat(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Unsupported Office format.');
    if (page !== undefined && (!Number.isSafeInteger(page) || page < 1)) throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', 'page must be a positive integer.');
    if (isWorkbook(format) && page === undefined) throw new DocumentError('DOCUMENT_PAGE_REQUIRED', 'Workbook images require an explicit printed page; sheet order is not printed page order.', { reason: 'selector-required', stage: 'export-pdf' });
    const signal = this.combinedSignal(args.signal);
    await this.ready;
    const sourceVersion = this.routedSnapshot(source)?.version ?? source.version;
    const sourceSlides = isPresentation(format);
    const dpi = args.dpi ?? this.config.renderDpi;
    if (sourceSlides && !args.crop && Number.isSafeInteger(dpi) && dpi >= 24 && dpi <= 600) {
      try { return await this.renderOfficeSlide(args, format, signal); }
      catch (error) {
        if (!(error instanceof DocumentError) || !(error.code === 'DOCUMENT_BACKEND_UNAVAILABLE'
          || error.code === 'DOCUMENT_UNSUPPORTED_FORMAT' || error.reason === 'output-too-large')) throw error;
      }
    }
    const pdf = await this.officePdf.convert({ source, format, signal, sourceSlides });
    const slides = sourceSlides ? sourceSlideMap(pdf.inspection, format) : undefined;
    aborted(signal);
    if (!(pdf.pdf instanceof Uint8Array) || pdf.pdf.length > this.config.maxArtifactBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Converted PDF exceeds the artifact limit.', { stage: 'export-pdf' });
    if (!Buffer.from(pdf.pdf).subarray(0, 5).equals(Buffer.from('%PDF-'))) throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Office provider returned invalid PDF bytes.', { stage: 'export-pdf', reason: 'invalid-output' });
    const renderedSource = {
      ...source,
      stat: async (activeSignal?: AbortSignal) => {
        const current = await source.stat(activeSignal);
        return current && { ...current, size: pdf.pdf.length };
      },
      open: async function* (activeSignal?: AbortSignal) { aborted(activeSignal); yield pdf.pdf; },
    };
    const rendered = await this.derive('render_page', { ...args, source: renderedSource, format: 'pdf', signal, expectedPageCount: slides?.count,
      derivation: { format, provider: pdf.backend, cacheKey: pdf.cacheKey, generation: pdf.generation, fingerprint: pdf.fingerprint } });
    await assertOfficeFileSource(source, sourceVersion, 'rasterize', signal);
    const warnings = [...(rendered.warnings ?? []), ...(pdf.inspection?.warnings ?? []),
      ...officeImageWarnings(format, pdf.missingFonts ?? [], 'Office export')];
    return { ...rendered, sourceFormat: format, sourceVersion, renderer: `${pdf.backend} + ${rendered.renderer}`,
      generation: pdf.generation, backend: pdf.backend, dpi,
      missingFonts: [...(pdf.missingFonts ?? [])],
      pageKind: slides ? 'slide' : isWorkbook(format) ? 'printed-page' : 'rendered-page',
      mapping: slides ? 'source-order-and-export-count-verified' : isWorkbook(format) ? 'unavailable' : 'rendered-pages',
      ...(slides && { sourceSlideHidden: slides.hidden.includes(rendered.page) }),
      ...(pdf.inspection?.docFieldVisibilityPreparation && { docFieldVisibilityPreparation: pdf.inspection.docFieldVisibilityPreparation }), warnings };
  }

  async renderPdfPages(args: ServiceArgs & { pages: PageSelection }): Promise<RenderBatchResult> {
    const { source, pages: requestedPages } = args;
    const signal = this.combinedSignal(args.signal);
    await this.ready;
    const jobConfig = pageImageConfig(this.config, args);
    const maxImages = jobConfig.maxReadImages;
    const maxTotalBytes = jobConfig.maxReadImageBytes;
    const snapshot = await this.snapshot(source, 'pdf', signal);
    let owned = false;
    try {
      const semanticOptions = {
        renderDpi: jobConfig.renderDpi,
        maxImageBytes: jobConfig.maxImageBytes,
        maxImagePixels: jobConfig.maxImagePixels,
        maxImageDimension: jobConfig.maxImageDimension,
      };
      const health = await this.rendererWorker.request(
        'health',
        { config: jobConfig, format: 'pdf', backend: 'rasterize' },
        { signal, timeoutMs: this.config.metadataTimeoutMs },
      );
      const backendFingerprint = health.renderFingerprint;
      if (typeof backendFingerprint !== 'string' || !backendFingerprint) {
        throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Worker did not report a backend fingerprint.');
      }
      const pageCacheKey = (page: number) => fingerprint({
        protocol: 2,
        security: this.securityIdentity(source),
        source: snapshot.hash,
        op: 'render_page',
        format: 'pdf',
        page,
        options: semanticOptions,
        ...(args.expectedPageCount !== undefined && { expectedPageCount: args.expectedPageCount }),
        ...(args.derivation ? { derivation: args.derivation } : {}),
        backendFingerprint,
      });
      const cachedByPage = new Map<number, PageRenderResult>();
      let pagesToRender: PageSelection = requestedPages;
      if (Array.isArray(requestedPages)) {
        if (requestedPages.length > maxImages) {
          throw new DocumentError('DOCUMENT_TOO_LARGE',
            `Selected ${requestedPages.length} pages, exceeding the ${maxImages}-image limit per read. Specify fewer pages.`,
            { stage: 'rasterize', reason: 'output-too-large' });
        }
        const missing: number[] = [];
        for (const page of requestedPages) {
          const hit = await this.cache.get(pageCacheKey(page), ['page.png']);
          aborted(signal);
          if (hit) cachedByPage.set(page, renderedImage(hit, true));
          else missing.push(page);
        }
        pagesToRender = missing;
      }
      if (isOpenPages(pagesToRender) || pagesToRender.length > 0) {
        const batchKey = fingerprint({
          protocol: 2,
          security: this.securityIdentity(source),
          source: snapshot.hash,
          op: 'render_pages',
          pages: pagesToRender,
          options: semanticOptions,
          maxImages,
          maxTotalBytes,
          ...(args.expectedPageCount !== undefined && { expectedPageCount: args.expectedPageCount }),
          ...(args.derivation ? { derivation: args.derivation } : {}),
          backendFingerprint,
        });
        const pending = this.flights.run(batchKey, async sharedSignal => {
          owned = true;
          try {
            const countHint = isOpenPages(pagesToRender) ? maxImages : pagesToRender.length;
            const timeoutMs = Math.min(this.config.totalTimeoutMs, Math.max(this.config.pdfPageRenderTimeoutMs * countHint, this.config.officeRenderTimeoutMs));
            const result = await this.rendererWorker.request('render_pages', {
              source: snapshot.file,
              outputDir: snapshot.outputDir,
              format: 'pdf',
              pages: pagesToRender,
              maxImages,
              maxTotalBytes,
              config: jobConfig,
              renderFingerprint: backendFingerprint,
              expectedPageCount: args.expectedPageCount,
            }, { signal: sharedSignal, timeoutMs });
            aborted(sharedSignal);
            if (result.renderFingerprint !== backendFingerprint) {
              throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'Document backend changed during processing; read the source again.', { retryable: true });
            }
            protocol(result.sourceSha256 === snapshot.hash);
            if (args.expectedPageCount !== undefined && result.pageCount !== args.expectedPageCount) throw slideMappingError();
            const entries = result.renderedPages;
            protocol(Array.isArray(entries) && entries.length >= 1);
            const artifacts: Record<string, Buffer> = {};
            let renderedBytes = 0;
            for (const entry of entries) {
              const png = await readArtifact(snapshot.outputDir!, entry.artifact, jobConfig.maxImageBytes);
              renderedBytes += png.byteLength;
              if (renderedBytes > maxTotalBytes) {
                throw new DocumentError('DOCUMENT_TOO_LARGE',
                  `Rendered pages exceed the ${maxTotalBytes}-byte total image budget; select fewer pages or lower dpi.`,
                  { stage: 'rasterize', reason: 'output-too-large' });
              }
              artifacts[entry.artifact] = png;
            }
            const expected = resolvePages(pagesToRender, result.pageCount ?? undefined, maxImages, 'render');
            validateResult('render_pages', result, artifacts, jobConfig, 'pdf', undefined, expected);
            const built: PageRenderResult[] = [];
            for (const entry of entries) {
              const png = artifacts[entry.artifact]!;
              const key = pageCacheKey(entry.page);
              const pageMeta: ParseMetadata = {
                derivedId: key,
                sourceFormat: 'pdf',
                sourceVersion: snapshot.version,
                sourceSha256: snapshot.hash,
                page: entry.page,
                pageCount: result.pageCount,
                width: entry.width,
                height: entry.height,
                dpi: jobConfig.renderDpi,
                crop: entry.crop ?? null,
                renderer: result.renderer,
                renderFingerprint: result.renderFingerprint,
                pageKind: 'physical-page',
                warnings: entry.warnings,
              };
              await this.cache.put(key, pageMeta, { 'page.png': png });
              built.push(renderedImage({ metadata: pageMeta, artifacts: { 'page.png': png } }, true));
            }
            return built;
          } finally {
            if (!this.rendererWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
          }
        }, signal);
        pending.catch(() => {});
        if (!owned) await rm(snapshot.directory, { recursive: true, force: true });
        const fresh = await pending;
        for (const item of fresh) cachedByPage.set(item.page, item);
      }
      aborted(signal);
      const current = await source.stat(signal);
      if (!current || current.version !== snapshot.version) {
        throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during PDF rendering; read it again.', { retryable: true });
      }
      const ordered = Array.isArray(requestedPages)
        ? requestedPages.map(page => cachedByPage.get(page)!)
        : [...cachedByPage.values()].sort((a, b) => a.page - b.page);
      protocol(ordered.length > 0 && ordered.every(Boolean));
      const totalBytes = ordered.reduce((sum, item) => sum + item.image.byteLength, 0);
      if (totalBytes > maxTotalBytes) {
        throw new DocumentError('DOCUMENT_TOO_LARGE',
          `Rendered pages exceed the ${maxTotalBytes}-byte total image budget; select fewer pages or lower dpi.`,
          { stage: 'rasterize', reason: 'output-too-large' });
      }
      const warnings = [...new Set(ordered.flatMap(item => item.warnings ?? []))];
      return {
        items: ordered,
        pageCount: ordered[0]!.pageCount,
        dpi: jobConfig.renderDpi,
        warnings,
      };
    } finally {
      if (!owned && !this.rendererWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
    }
  }

  private async renderOfficeSlides(args: ServiceArgs & { pages: PageSelection }, format: PresentationFormat, signal: AbortSignal): Promise<RenderBatchResult> {
    const { source, pages } = args;
    const config = pageImageConfig(this.config, args);
    const limits = {
      dpi: config.renderDpi,
      maxImages: config.maxReadImages,
      maxSingleBytes: config.maxImageBytes,
      maxTotalBytes: config.maxReadImageBytes,
      maxPixels: config.maxImagePixels,
      maxDimension: config.maxImageDimension,
    };
    const binding = await this.officeHost.bind('renderImages', signal);
    const snapshot = await this.snapshot(source, format, signal);
    const renderFingerprint = fingerprint(['office-direct-slide-1', binding.fingerprint, {
      dpi: limits.dpi,
      maxPixels: limits.maxPixels,
      maxDimension: limits.maxDimension,
      maxBytes: limits.maxSingleBytes,
    }]);
    const pageKey = (page: number) => fingerprint({ purpose: renderFingerprint, security: this.securityIdentity(source), source: snapshot.hash, format, page });
    const cached = new Map<number, PageRenderResult>();
    let missing: PageSelection = pages;
    if (Array.isArray(pages)) {
      if (pages.length > limits.maxImages) {
        await rm(snapshot.directory, { recursive: true, force: true });
        throw new DocumentError('DOCUMENT_TOO_LARGE',
          `Selected ${pages.length} slides, exceeding the ${limits.maxImages}-image limit per read. Specify fewer pages.`,
          { stage: 'rasterize', reason: 'output-too-large' });
      }
      const uncached: number[] = [];
      for (const page of pages) {
        const hit = await this.cache.get(pageKey(page), ['page.png']);
        aborted(signal);
        if (hit) cached.set(page, renderedImage(hit, true));
        else uncached.push(page);
      }
      missing = uncached;
    }
    let owned = false;
    try {
      if (isOpenPages(missing) || missing.length > 0) {
        const flightKey = fingerprint({ purpose: renderFingerprint, security: this.securityIdentity(source), source: snapshot.hash, format, missing, maxImages: limits.maxImages, maxTotalBytes: limits.maxTotalBytes });
        const painted = await this.flights.run(flightKey, async sharedSignal => {
          owned = true;
          try {
            const batch = await paintOfficeSlides({
              host: this.officeHost,
              binding,
              snapshot,
              format,
              pages: missing,
              ...limits,
              maxInputBytes: config.maxInputBytes,
              signal: sharedSignal,
              validate: (bytes, extension, active, sourceSlides) => this.inspectOfficeBytes(bytes, extension, active, sourceSlides),
            });
            const items: PageRenderResult[] = [];
            for (const slide of batch.slides) {
              const key = pageKey(slide.page);
              const metadata: ParseMetadata = {
                derivedId: key,
                renderFingerprint,
                renderer: 'dsh-office-kit-slide',
                backend: 'dsh-office-kit',
                generation: binding.generation,
                format,
                sourceFormat: format,
                sourceVersion: snapshot.version,
                page: slide.page,
                pageCount: batch.count,
                pageKind: 'slide',
                mapping: 'source-order-and-render-count-verified',
                sourceSlideHidden: slide.hidden,
                width: slide.width,
                height: slide.height,
                dpi: batch.dpi,
                missingFonts: batch.missingFonts,
                warnings: [...batch.warnings, ...officeImageWarnings(format, batch.missingFonts, 'Office slide renderer')],
              };
              await this.cache.put(key, metadata, { 'page.png': slide.image });
              items.push(renderedImage({ metadata, artifacts: { 'page.png': slide.image } }, true));
            }
            return items;
          } finally {
            if (!this.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
          }
        }, signal);
        for (const item of painted) cached.set(item.page, item);
      }
      await assertOfficeFileSource(source, snapshot.version, 'rasterize', signal);
      await this.officeHost.assertCurrent(binding, signal);
      const ordered = Array.isArray(pages)
        ? pages.map(page => cached.get(page)!)
        : [...cached.values()].sort((a, b) => a.page - b.page);
      protocol(ordered.length > 0 && ordered.every(Boolean));
      const totalBytes = ordered.reduce((sum, item) => sum + item.image.byteLength, 0);
      if (totalBytes > limits.maxTotalBytes) {
        throw new DocumentError('DOCUMENT_TOO_LARGE',
          `Rendered slides exceed the ${limits.maxTotalBytes}-byte total image budget; select fewer pages or lower dpi.`,
          { stage: 'rasterize', reason: 'output-too-large' });
      }
      const missingFonts = [...new Set(ordered.flatMap(item => item.missingFonts ?? []))];
      const warnings = [...new Set(ordered.flatMap(item => item.warnings ?? []))];
      return {
        items: ordered,
        pageCount: ordered[0]!.pageCount,
        dpi: limits.dpi,
        missingFonts,
        warnings,
      };
    } finally {
      if (!owned && !this.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
    }
  }

  async renderOfficePages(args: ServiceArgs & { pages: PageSelection }): Promise<RenderBatchResult> {
    const { source, format, pages } = args;
    if (isEbook(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Ebooks provide structural text reading; fixed page image rendering is unavailable.');
    if (!isDocumentFormat(format)) throw new DocumentError('DOCUMENT_UNSUPPORTED_FORMAT', 'Unsupported Office format.');
    const signal = this.combinedSignal(args.signal);
    await this.ready;
    const sourceVersion = this.routedSnapshot(source)?.version ?? source.version;
    const sourceSlides = isPresentation(format);
    const dpi = args.dpi ?? this.config.renderDpi;
    if (sourceSlides && !args.crop && Number.isSafeInteger(dpi) && dpi >= 24 && dpi <= 600) {
      try {
        return await this.renderOfficeSlides(args, format, signal);
      } catch (error) {
        if (!(error instanceof DocumentError) || !(error.code === 'DOCUMENT_BACKEND_UNAVAILABLE'
          || error.code === 'DOCUMENT_UNSUPPORTED_FORMAT' || error.reason === 'output-too-large')) throw error;
      }
    }
    const pdf = await this.officePdf.convert({ source, format, signal, sourceSlides });
    const slides = sourceSlides ? sourceSlideMap(pdf.inspection, format) : undefined;
    aborted(signal);
    if (!(pdf.pdf instanceof Uint8Array) || pdf.pdf.length > this.config.maxArtifactBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Converted PDF exceeds the artifact limit.', { stage: 'export-pdf' });
    }
    if (!Buffer.from(pdf.pdf).subarray(0, 5).equals(Buffer.from('%PDF-'))) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Office provider returned invalid PDF bytes.', { stage: 'export-pdf', reason: 'invalid-output' });
    }
    const renderedSource = {
      ...source,
      stat: async (activeSignal?: AbortSignal) => {
        const current = await source.stat(activeSignal);
        return current && { ...current, size: pdf.pdf.length };
      },
      open: async function* (activeSignal?: AbortSignal) { aborted(activeSignal); yield pdf.pdf; },
    };
    const batch = await this.renderPdfPages({
      ...args,
      source: renderedSource,
      format: 'pdf',
      pages,
      signal,
      expectedPageCount: slides?.count,
      derivation: { format, provider: pdf.backend, cacheKey: pdf.cacheKey, generation: pdf.generation, fingerprint: pdf.fingerprint },
    });
    await assertOfficeFileSource(source, sourceVersion, 'rasterize', signal);
    const sharedWarnings = [...(pdf.inspection?.warnings ?? []), ...officeImageWarnings(format, pdf.missingFonts ?? [], 'Office export')];
    const items = batch.items.map(rendered => ({
      ...rendered,
      sourceFormat: format,
      sourceVersion,
      renderer: `${pdf.backend} + ${rendered.renderer}`,
      generation: pdf.generation,
      backend: pdf.backend,
      dpi,
      missingFonts: [...(pdf.missingFonts ?? [])],
      pageKind: slides ? 'slide' : isWorkbook(format) ? 'printed-page' : 'rendered-page',
      mapping: slides ? 'source-order-and-export-count-verified' : isWorkbook(format) ? 'unavailable' : 'rendered-pages',
      ...(slides && rendered.page !== undefined ? { sourceSlideHidden: slides.hidden.includes(rendered.page) } : {}),
      ...(pdf.inspection?.docFieldVisibilityPreparation ? { docFieldVisibilityPreparation: pdf.inspection.docFieldVisibilityPreparation } : {}),
      warnings: [...new Set([...(rendered.warnings ?? []), ...sharedWarnings])],
    }));
    return {
      items,
      pageCount: batch.pageCount,
      dpi,
      missingFonts: [...(pdf.missingFonts ?? [])],
      warnings: [...new Set([...(batch.warnings ?? []), ...sharedWarnings])],
    };
  }

  async renderWorksheetAreas(args: ServiceArgs): Promise<RenderBatchResult> {
    if (!this.config.enableWorksheetRangeImages) {
      throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'Worksheet range images are disabled.', { reason: 'worksheet-render-unavailable' });
    }
    if (args.page !== undefined || args.pages !== undefined) {
      throw new DocumentError('INVALID_ARGS', 'pages and sheet/range are mutually exclusive', { reason: 'range-invalid' });
    }
    const selection = args.selection?.sheet || args.selection?.range
      ? normalizeSelection(args.format, args.selection, this.config)
      : undefined;
    const jobConfig = pageImageConfig(this.config, args);
    const signal = this.combinedSignal(args.signal);
    const snapshot = await this.snapshot(args.source, args.format, signal);
    let owned = false;
    try {
      const health = await this.rangeRenderer.health(signal);
      const key = fingerprint({
        protocol: 4,
        op: selection?.sheet ? WORKSHEET_REVEAL_SCHEMA : 'worksheet-areas-all-1',
        inputPolicy: 'source-content-1',
        security: this.securityIdentity(args.source),
        source: snapshot.hash,
        format: args.format,
        selection: selection ?? null,
        renderer: health.fingerprint,
        generation: health.generation,
        dpi: jobConfig.renderDpi,
        maxImages: jobConfig.maxReadImages,
        maxTotalBytes: jobConfig.maxReadImageBytes,
        maxImageBytes: jobConfig.maxImageBytes,
        maxImagePixels: jobConfig.maxImagePixels,
        maxImageDimension: jobConfig.maxImageDimension,
      });
      const pending = this.flights.run(key, async sharedSignal => {
        owned = true;
        try {
          const hit = await this.cache.get(key);
          aborted(sharedSignal);
          if (hit) return hit;
          let rasterSource: SourceSnapshot = snapshot;
          let prepMeta: Record<string, unknown> = {};
          let prepWarnings: string[] = [];
          if (selection?.sheet) {
            const prepared = await prepareWorksheetRaster(this, args.source, snapshot, args.format, { ...selection, sheet: selection.sheet }, sharedSignal);
            rasterSource = prepared.rasterSource;
            prepMeta = prepared.metadata;
            prepWarnings = prepared.warnings;
          } else if (args.format === 'xls') {
            const prepared = await this.prepareLegacySnapshot(snapshot, args.format, sharedSignal);
            rasterSource = prepared;
            prepWarnings = this.preparationWarnings(prepared.containerPreparation);
            if (prepared.containerPreparation) prepMeta = { containerPreparation: prepared.containerPreparation };
          }
          const rendered = await this.rangeRenderer.renderAreas(rasterSource, {
            ...(selection?.sheet !== undefined ? { sheet: selection.sheet } : {}),
            ...(selection?.range !== undefined ? { range: selection.range } : {}),
            expectedGeneration: health.generation,
            format: args.format,
            signal: sharedSignal,
            imageLimits: args.imageLimits,
            dpi: jobConfig.renderDpi,
            maxImages: jobConfig.maxReadImages,
            maxTotalBytes: jobConfig.maxReadImageBytes,
          });
          const artifacts: Record<string, Buffer> = {};
          const imageEntries = rendered.images.map((item, index) => {
            const name = `area-${index + 1}.png`;
            artifacts[name] = item.image;
            return { artifact: name, width: item.width, height: item.height, sheet: item.sheet, range: item.range, imageSha256: item.imageSha256 };
          });
          const metadata: ParseMetadata = {
            ...prepMeta,
            sourceSha256: snapshot.hash,
            sourceVersion: snapshot.version,
            sourceFormat: args.format,
            derivedId: key,
            generation: health.generation,
            renderer: rendered.renderer,
            renderFingerprint: rendered.renderFingerprint,
            representation: rendered.representation,
            pageKind: rendered.pageKind,
            pageCount: rendered.pageCount,
            dpi: rendered.dpi,
            missingFonts: rendered.missingFonts,
            imageEntries,
            warnings: [...new Set([...rendered.warnings, ...prepWarnings])],
          };
          aborted(sharedSignal);
          await this.cache.put(key, metadata, artifacts);
          return { metadata, artifacts };
        } finally {
          if (!this.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
        }
      }, signal);
      pending.catch(() => {});
      if (!owned) await rm(snapshot.directory, { recursive: true, force: true });
      const result = await pending;
      aborted(signal);
      const current = await args.source.stat(signal);
      if (!current || current.version !== snapshot.version) {
        throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during worksheet rendering.', { retryable: true });
      }
      await this.rangeRenderer.assertGeneration(health.generation, signal);
      const meta = result.metadata;
      const entries = meta.imageEntries as { artifact: string; width: number; height: number; sheet: string; range: string; imageSha256: string }[] | undefined;
      protocol(Array.isArray(entries) && entries.length > 0);
      const items: RenderResult[] = entries.map(entry => ({
        ...meta,
        page: undefined,
        image: Buffer.from(cachedArtifact(result, entry.artifact)),
        width: entry.width,
        height: entry.height,
        dpi: typeof meta.dpi === 'number' ? meta.dpi : jobConfig.renderDpi,
        pageCount: typeof meta.pageCount === 'number' ? meta.pageCount : undefined,
        pageKind: 'worksheet-range',
        selection: { sheet: entry.sheet, ...(entry.range ? { range: entry.range } : {}) },
        missingFonts: Array.isArray(meta.missingFonts) ? [...(meta.missingFonts as string[])] : [],
      }));
      return {
        items,
        pageCount: typeof meta.pageCount === 'number' ? meta.pageCount : undefined,
        dpi: typeof meta.dpi === 'number' ? meta.dpi : jobConfig.renderDpi,
        missingFonts: Array.isArray(meta.missingFonts) ? [...(meta.missingFonts as string[])] : [],
        warnings: Array.isArray(meta.warnings) ? [...meta.warnings] : [],
      };
    } finally {
      if (!owned && !this.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true });
    }
  }

  async renderRange(args: ServiceArgs): Promise<RenderResult> {
    if (!this.config.enableWorksheetRangeImages) throw new DocumentError('DOCUMENT_BACKEND_UNAVAILABLE', 'Worksheet range images are disabled.', { reason: 'worksheet-render-unavailable' });
    if (args.page !== undefined) throw new DocumentError('INVALID_ARGS', 'page and sheet/range are mutually exclusive', { reason: 'range-invalid' });
    const selection = normalizeSelection(args.format, args.selection, this.config);
    if (!selection?.sheet || !selection.range) throw new DocumentError('INVALID_ARGS', 'worksheet images require both an exact sheet and a closed range', { reason: 'selector-required' });
    const sheet = selection.sheet;
    const signal = this.combinedSignal(args.signal);
    const snapshot = await this.snapshot(args.source, args.format, signal);
    let owned = false;
    try {
      const health = await this.rangeRenderer.health(signal);
      const key = fingerprint({ protocol: 3, op: WORKSHEET_REVEAL_SCHEMA, inputPolicy: 'source-content-1', security: this.securityIdentity(args.source), source: snapshot.hash, format: args.format,
        selection, renderer: health.fingerprint, generation: health.generation, dpi: args.dpi ?? this.config.renderDpi, imageLimits: args.imageLimits ?? {},
        maxImageBytes: this.config.maxImageBytes, maxImagePixels: this.config.maxImagePixels, maxImageDimension: this.config.maxImageDimension });
      const pending = this.flights.run(key, async sharedSignal => {
        owned = true;
        try {
          const hit = await this.cache.get(key, ['page.png']);
          aborted(sharedSignal);
          if (hit) return hit;
          const prepared = await prepareWorksheetRaster(this, args.source, snapshot, args.format, { ...selection, sheet }, sharedSignal);
          const rendered = await this.rangeRenderer.render(prepared.rasterSource, { ...selection, expectedGeneration: health.generation, format: args.format, signal: sharedSignal, imageLimits: args.imageLimits, dpi: args.dpi });
          const { image, ...metadata } = rendered;
          const value = { metadata: { ...metadata, ...prepared.metadata, sourceSha256: snapshot.hash, sourceVersion: snapshot.version, sourceFormat: args.format, derivedId: key,
            generation: health.generation, selection, warnings: [...new Set([...metadata.warnings, ...prepared.warnings])] }, artifacts: { 'page.png': image } };
          aborted(sharedSignal);
          await this.cache.put(key, value.metadata, value.artifacts);
          return value;
        } finally { if (!this.officeWorker.cleanupFailure) await rm(snapshot.directory, { recursive: true, force: true }); }
      }, signal);
      pending.catch(() => {});
      if (!owned) await rm(snapshot.directory, { recursive: true, force: true });
      const result = await pending;
      aborted(signal);
      const current = await args.source.stat(signal);
      if (!current || current.version !== snapshot.version) throw new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed during worksheet rendering.', { retryable: true });
      await this.rangeRenderer.assertGeneration(health.generation, signal);
      return renderedImage(result, false);
    } finally { if (!owned) await rm(snapshot.directory, { recursive: true, force: true }); }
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
