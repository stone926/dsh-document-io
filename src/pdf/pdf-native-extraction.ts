import { createHash } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { open, readFile, rm } from 'node:fs/promises';
import { availableParallelism } from 'node:os';
import { join } from 'node:path';
import { createInterface } from 'node:readline';
import { fileURLToPath } from 'node:url';
import { Worker } from 'node:worker_threads';
import { DEFAULT_CONFIG } from '../config.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { hashDistModules } from '../module-digest.js';
import { distUrl } from '../package-root.js';
import { resolvedPackage } from '../package-identity.js';
import { PDF_NATIVE_ARTIFACTS as names, PdfNativeArtifacts } from './pdf-native-artifacts.js';
import { PDF_DECLARATION_PACKAGE, pdfDeclarationDistribution, pdfDeclarationPackageEntry } from './pdf-native-declaration-package.js';
import { emphasisEvidence, fontCodeRepairs } from './pdf-native-declaration-reading.js';
import { hasInvalidUtf16, pdfPageDiagnostics } from './pdf-native-diagnostics.js';
import type { PdfCharacterCounts, PdfDiagnosticAlert, PdfSemanticQuality } from './pdf-native-diagnostics.js';
import { layoutNativePdfPage } from './pdf-native-layout.js';
import type { PdfPageCache } from './pdf-native-page-cache.js';
import { PDF_DEFAULT_PAGES_PER_WORKER, pdfProjectionPolicy, pdfStructurePolicy } from './pdf-native-policy.js';
import type { PdfNativeConfig, PdfProjectionPolicy } from './pdf-native-policy.js';
import { projectNativePdfPage } from './pdf-native-projection.js';
import type { PdfLineMapping } from './pdf-native-projection.js';
import { decodePdfPuaFragment, pdfPuaPolicy } from './pdf-native-pua.js';
import { annotationPlacements, pageVisualIndex } from './pdf-native-annotation-anchors.js';
import type { PdfVisualIndex } from './pdf-structure.js';
import { positionedImages } from './pdf-native-image-labels.js';
import { pdfPageText } from './pdf-native-page-text.js';
import { pdfRasterRegions } from './pdf-native-raster-regions.js';
import { collectHorizontalStyleRules } from './pdf-native-inline-styles.js';
import { analyzePdfVisualCoverage, framedPdfFigures, uncoveredVectorRegions, pdfVectorDiagramNote, PDF_VECTOR_NOTE_REASON, PDF_VISUAL_GRAPHICS_CODE, pdfVectorBudgetAlert, pdfVectorDiagramAlert } from './pdf-native-visual-coverage.js';
import { pdfHorizontalArrowShafts, pdfVectorDiagramClusters } from './pdf-native-vector-diagrams.js';
import { pdfRuledTable, pdfTableCellCovers, pdfTableCellProjector, pdfTableSourceRange } from './pdf-native-ruled-table.js';
import { pdfSourceLineOffsets } from './pdf-native-projected-glyphs.js';
import { pdfDeclarationLines, pdfSourceLines, pdfWhitespaceOnly } from './pdf-native-source.js';
import { openPdfiumDocument } from './pdfium-engine.js';
import type { PdfiumDocument, PdfiumImageObject } from './pdfium-engine.js';
import { readPdfiumSource } from './pdfium-engine-document.js';
import { pdfiumRuntime, pdfTextStage } from './pdfium-engine-runtime.js';
import { SYMBOL_MAPS_FILE } from '../font/symbol-maps.js';
import { ADOBE_GLYPH_LIST_FILE, ZAPF_DINGBATS_GLYPH_LIST_FILE } from '../font/font-pua.js';
import { TEX_MATH_GLYPH_LIST_FILE } from './pdf-native-type1-encoding.js';
import { currentRecoveryMode, type RecoveryMode } from '../recovery-policy.js';

export type { PdfNativeConfig } from './pdf-native-policy.js';

const representation = 'pdf-document-text';
const pdfTextError = (code: string, message: string) => new DocumentError(`DOCUMENT_${code}`, message, { stage: 'pdf-text' });
const outputBatchCharacters = 32 * 1024;
const bufferSha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

async function implementationDigest() {
  const hash = createHash('sha256');
  await hashDistModules(hash, 'pdfText');
  const parser = await resolvedPackage(PDF_DECLARATION_PACKAGE, fileURLToPath(pdfDeclarationPackageEntry()));
  if (!parser || parser.version !== '2.11.1') throw pdfTextError('BACKEND_UNAVAILABLE', 'PDF source parser package metadata is unavailable or the version is unsupported. Reinstall the document plugin and its dependencies.');
  const distribution = await readFile(pdfDeclarationDistribution()).catch(error => {
    throw memoryFailure(error) ?? pdfTextError('BACKEND_UNAVAILABLE', 'PDF source parser distribution is unavailable. Reinstall the document plugin and its dependencies.');
  });
  hash.update(`${PDF_DECLARATION_PACKAGE}\0${parser.version}\0`).update(distribution);
  hash.update('symbol_maps.json\0').update(await readFile(SYMBOL_MAPS_FILE));
  hash.update('adobe-glyph-list.json\0').update(await readFile(ADOBE_GLYPH_LIST_FILE));
  hash.update('zapfdingbats-glyph-list.json\0').update(await readFile(ZAPF_DINGBATS_GLYPH_LIST_FILE));
  hash.update('tex-math-glyph-list.json\0').update(await readFile(TEX_MATH_GLYPH_LIST_FILE));
  return hash.digest('hex');
}

let implementation: Promise<string> | undefined;

export async function nativePdfHealth(config: PdfNativeConfig = {}) {
  const projectionPolicy = pdfProjectionPolicy(config);
  const [runtime, code] = await Promise.all([pdfiumRuntime(), implementation ??= implementationDigest().catch(error => {
    implementation = undefined;
    throw error;
  })]);
  const textPolicy = { extractor: 'pdfium', method: 'FPDFText_GetText', sort: false,
    recoveryMode: currentRecoveryMode(),
    structures: pdfStructurePolicy(config), rasterRegions: 'bounded soft-mask geometry near native text',
    vectorRegions: 'bounded page-space path geometry and diagram topology',
    missingRangeGlyphs: 'recover indexed Unicode or mark unknown', clip: 'page and graphics-state bounds, including rotated pages',
    order: 'evidenced-framed-panels-horizontal-flow-numbered-list-printed-line-numbers-form-labels-or-native-body-with-evidenced-marginal-lines', puaPolicy: pdfPuaPolicy(),
    layout: 'independently framed panels in row-major order; evidenced single horizontal flow or aligned numbered list in vertical order; monospaced code lines with sequential gutter numbers on shared baselines; geometrically anchored form labels; positioned labels inside composite figure objects; evidenced horizontal Chinese glyph order; filled-rule table grid; evidenced marginal metadata separated' };
  const versions = { node: process.versions.node, pdfium: runtime.identity };
  const fingerprint = createHash('sha256').update(JSON.stringify({ versions, runtime: { platform: process.platform, machine: process.arch,
    fontPolicy: runtime.fontPolicy },
    code, textPolicy, projectionPolicy })).digest('hex');
  return { versions, pdfTextFingerprint: fingerprint, parseFingerprint: fingerprint,
    textPolicy, projectionPolicy, backend: 'pdf-text', representation };
}

interface PageIndexEntry {
  images?: PdfiumImageObject[];
  visual?: PdfVisualIndex;
  page: number; markerLine: number; startLine: number; endLine: number;
  readingRange: { startLine: number; endLine: number }; marker: { text: string; origin: 'generated'; reason: 'page-marker' };
  sourceTextArtifact: typeof names.raw; sourceTextPointer: string; mapping: 'physical-page-only';
}

async function appendReading(files: PdfNativeArtifacts, rows: Iterable<[string, PdfLineMapping]>, lineCount: number) {
  let view = '', mappings = '';
  for (const [line, mapping] of rows) {
    view += `${line}\n`;
    mappings += `${lineCount ? ',' : ''}${JSON.stringify({ line: ++lineCount, ...mapping })}`;
    if (view.length + mappings.length >= outputBatchCharacters) {
      await files.append(names.view, view);
      await files.append(names.sourceMap, mappings);
      view = mappings = '';
    }
  }
  await files.append(names.view, view);
  await files.append(names.sourceMap, mappings);
  return lineCount;
}

export function pdfParallelism(pageCount: number, config: PdfNativeConfig, available = availableParallelism()) {
  const pages = config.pdfPagesPerWorker ?? PDF_DEFAULT_PAGES_PER_WORKER;
  return Math.max(1, Math.min(config.pdfMaxWorkers ?? DEFAULT_CONFIG.pdfMaxWorkers, available, Math.floor(pageCount / pages)));
}

interface ExtractedPageRecord {
  images?: PdfiumImageObject[];
  visual?: PdfVisualIndex;
  page: number;
  rawJson: string;
  diagJson: string;
  counts: PdfCharacterCounts;
  alerts: PdfDiagnosticAlert[];
  semanticQuality: PdfSemanticQuality;
  rows: [string, PdfLineMapping][];
}

interface ShardPageMeta {
  images?: PdfiumImageObject[];
  visual?: PdfVisualIndex;
  page: number;
  counts: PdfCharacterCounts;
  alerts: PdfDiagnosticAlert[];
  semanticQuality: PdfSemanticQuality;
  lineCount: number;
}

export interface PdfChunkRequest {
  mode: 'pdf-chunk';
  placements?: ReturnType<typeof annotationPlacements>;
  recoveryMode: RecoveryMode;
  sharedBytes: SharedArrayBuffer;
  startPage: number;
  endPage: number;
  shardPrefix: string;
  skipDeclarations: boolean;
  projectionPolicy: PdfProjectionPolicy;
  maxXmlTextChars: number;
  maxPdfPageImages: number;
  maxArtifactBytes: number;
  maxViewBytes: number;
}

async function extractSinglePdfPage(
  document: PdfiumDocument,
  number: number,
  projectionPolicy: PdfProjectionPolicy,
  maxXmlTextChars: number, maxPdfPageImages: number, placements?: ReturnType<typeof annotationPlacements>,
): Promise<ExtractedPageRecord> {
  const native = await document.readPage(number, maxXmlTextChars, maxPdfPageImages);
  if (typeof native.text !== 'string') throw pdfTextError('PARSE_FAILED', 'Native PDF text extraction returned invalid text.');
  const { declarations, wrapHyphens, projectedPage, characters, pua, glyphReadings, symbolControls, replacements } = pdfPageText(native);
  const logicalLines = pdfSourceLines(projectedPage.text);
  const declaredEmpty = declarations.length > 0 && pdfWhitespaceOnly(projectedPage.text)
    && declarations.some(declaration => declaration.kind === 'ActualText');
  const declarationLines = pdfDeclarationLines(projectedPage.text, logicalLines, declarations);
  const { layout, audit } = layoutNativePdfPage(projectedPage, logicalLines, characters, declarationLines, number);
  const rasterRegions = pdfRasterRegions(native, characters, layout);
  const arrows = pdfHorizontalArrowShafts(native);
  const vector = pdfVectorDiagramClusters(native, arrows.shafts, layout, logicalLines);
  const vectorDiagramClusters = vector.regions;
  if (layout && vectorDiagramClusters.length) layout.vectorRegions = vectorDiagramClusters;
  const lineOffsets = pdfSourceLineOffsets(projectedPage.text);
  let table = layout && !layout.panels && characters && (native.filledRules || native.shapes)
    ? pdfRuledTable(native.filledRules ?? [], characters, logicalLines, Math.min(projectionPolicy.lineWidth, projectionPolicy.maxLineChars),
      pdfTableCellProjector(lineOffsets, replacements), native.shapes)
    : undefined;
  if (table && layout) {
    const [start, end] = pdfTableSourceRange(table);
    const slot = layout.order.indexOf(start);
    const cells = table.flatMap(row => row.cells);
    const inTable = (line: number) => start <= line && line < end;
    const ambiguous = (sourceLine: number, sourceOffsetUtf16: number, length: number) => inTable(sourceLine)
      && !pdfTableCellCovers(cells, sourceLine, sourceOffsetUtf16 - lineOffsets[sourceLine - 1]!, length);
    const scalarWidth = (offset: number) => projectedPage.text.codePointAt(offset)! > 0xffff ? 2 : 1;
    if (slot < 0 || layout.order.slice(slot, slot + end - start).some((line, index) =>
      line !== start + index || layout.lines.get(line)?.contentLayer !== 'body')
      || [...pua.audit.mappings, ...pua.audit.unmappedMarkers].some(({ sourceLine, sourceOffsetUtf16 }) =>
        ambiguous(sourceLine, sourceOffsetUtf16, scalarWidth(sourceOffsetUtf16)))
      || glyphReadings.some(reading => ambiguous(reading.sourceLine, reading.sourceOffsetUtf16,
        reading.reason === 'unresolved-font-code' ? reading.backendText.length : reading.declaredText.length))
      || [...symbolControls.lines].some(inTable)) table = undefined;
  }
  if (table) {
    audit.tableRows = table.length;
    audit.boundary += ' Continuous grid lines and glyph positions establish table rows and cells.';
  }
  let resolvedMappingErrors = 0;
  let charOffset = 0;
  for (const character of projectedPage.characters) {
    if (character.unicodeMapError && !hasInvalidUtf16(character.text) && !symbolControls.replacements.has(charOffset)) {
      resolvedMappingErrors++;
    }
    charOffset += character.text.length;
  }
  const diagnostics = {
    ...pdfPageDiagnostics(projectedPage.text, number, pua.audit, audit, resolvedMappingErrors, native.declarationIssues,
      declaredEmpty, symbolControls.controlOffsets, glyphReadings),
    fontCodeRepairs: fontCodeRepairs(declarations),
    underDots: emphasisEvidence(declarations),
  };
  const conflicts = diagnostics.underDots?.alternates;
  if (conflicts?.length) {
    diagnostics.semanticQuality = 'known-loss';
    diagnostics.alerts.push({ code: 'PDF_EMPHASIS_ALTERNATE', count: conflicts.length,
      message: 'An emphasis dot carries a conflicting ActualText value. See underDots.alternates' });
  }
  const imageCoverage = analyzePdfVisualCoverage(native, characters, diagnostics.counts.nonWhitespaceCharacters, rasterRegions);
  const visualCoverage = vectorDiagramClusters.length
    ? { ...imageCoverage, vectorDiagramCount: vectorDiagramClusters.length }
    : imageCoverage;
  const figures = table ? undefined : framedPdfFigures(native, layout);
  if (visualCoverage?.sparseOverImagePercent !== undefined) {
    diagnostics.alerts.push({
      code: 'PDF_SPARSE_TEXT_OVER_IMAGE',
      params: { percent: visualCoverage.sparseOverImagePercent },
      message: `Sparse text over an image (${visualCoverage.sparseOverImagePercent}% coverage). Inspect the page image`,
    });
  }
  if (visualCoverage?.scannedTextLayer) {
    diagnostics.alerts.push({
      code: 'PDF_SCANNED_TEXT_LAYER',
      severity: 'info',
      message: 'This page combines a scan with OCR text. Verify symbols, digits and handwriting against the page image',
    });
  }
  if (arrows.incomplete || vector.incomplete) diagnostics.alerts.push(pdfVectorBudgetAlert());
  if (vectorDiagramClusters.length) {
    diagnostics.alerts.push(pdfVectorDiagramAlert(vectorDiagramClusters.length));
  } else if (rasterRegions.length) {
    diagnostics.alerts.push({
      code: PDF_VISUAL_GRAPHICS_CODE,
      severity: 'info',
      count: rasterRegions.length,
      message: `Masked raster visual graphics (${rasterRegions.length} region(s)) appear outside the extracted text layer. Inspect the page image`,
    });
  } else if (visualCoverage?.embeddedVisualCount) {
    diagnostics.alerts.push({
      code: PDF_VISUAL_GRAPHICS_CODE,
      severity: 'info',
      count: visualCoverage.embeddedVisualCount,
      message: `Embedded visual graphics (${visualCoverage.embeddedVisualCount} image(s)) appear on this page outside the text layer. Inspect the page image`,
    });
  } else if (figures?.length) {
    diagnostics.alerts.push({
      code: PDF_VISUAL_GRAPHICS_CODE,
      severity: 'info',
      count: figures.length,
      message: 'Text labels and embedded graphics share a figure. Inspect the page image for spatial relationships',
    });
  }
  const rawVisualCoverage = visualCoverage && (visualCoverage.sparseOverImagePercent !== undefined || visualCoverage.embeddedVisualCount !== undefined)
    ? {
      ...(visualCoverage.sparseOverImagePercent !== undefined ? { sparseOverImagePercent: visualCoverage.sparseOverImagePercent } : {}),
      ...(visualCoverage.embeddedVisualCount !== undefined ? { embeddedVisualCount: visualCoverage.embeddedVisualCount } : {}),
      ...(visualCoverage.imagePosition && { imagePosition: visualCoverage.imagePosition }),
    }
    : undefined;
  const horizontalStyleRules = collectHorizontalStyleRules(native.filledRules, native.strokedHorizontalRules, arrows.shafts);
  const viewText = glyphReadings.length || symbolControls.replacements.size
    ? decodePdfPuaFragment(projectedPage.text, 0, replacements) : pua.text;
  const rows = Array.from(projectNativePdfPage(
    viewText, number, projectionPolicy, pua.audit, layout, declarationLines, declaredEmpty, table,
    rasterRegions, characters, visualCoverage, horizontalStyleRules, native.width, figures, wrapHyphens.lines, symbolControls.lines,
    projectedPage.text, [...(native.filledRules ?? []), ...(native.strokedHorizontalRules ?? []), ...(native.shortBars ?? [])], native.cropTop, glyphReadings, replacements,
  ));
  if (vectorDiagramClusters.length) {
    const visible = uncoveredVectorRegions(vectorDiagramClusters, rows.map(([, mapping]) => mapping));
    const i = rows.findIndex(([, m]) => m.origin === 'generated' && m.reason === PDF_VECTOR_NOTE_REASON);
    if (i >= 0 && !visible) rows.splice(i, 1);
    else if (i >= 0 && visible !== vectorDiagramClusters.length) rows[i]![0] = pdfVectorDiagramNote(number, visible);
  }
  let inlineGraphics = 0;
  for (const [, mapping] of rows) if ('inlineStyles' in mapping) {
    for (const style of mapping.inlineStyles ?? []) if (style.kind === 'graphic') inlineGraphics++;
  }
  if (inlineGraphics) diagnostics.alerts.push({
    code: 'PDF_INLINE_GRAPHICS', count: inlineGraphics, severity: 'info',
    message: 'Inline graphics appear as [graphic]. Inspect the page image for their content',
  });
  const rawJson = JSON.stringify({
    page: number,
    text: projectedPage.text,
    ...(projectedPage.text !== native.text && { nativeText: native.text }),
    ...(declarations.length && { declarations }),
    ...(wrapHyphens.offsets.length && { wrapHyphenOffsets: wrapHyphens.offsets }),
    ...(rasterRegions.length && { rasterRegions }),
    ...(vectorDiagramClusters.length && { vectorDiagramClusters }),
    ...(native.fontTrustIssues?.length && { fontTrustIssues: native.fontTrustIssues }),
    ...(rawVisualCoverage && { visualCoverage: rawVisualCoverage }),
    ...(figures && { figureFrames: figures.map(figure => figure.bbox) }),
    diagnostics,
  });
  const diagJson = JSON.stringify(diagnostics);
  return {
    page: number,
    rawJson,
    images: placements?.get(number)?.some(item => item.type === 'Redact') ? native.imageObjects
      : positionedImages(native, characters, replacements),
    visual: pageVisualIndex(native, placements?.get(number), characters, replacements),
    diagJson,
    counts: diagnostics.counts,
    alerts: diagnostics.alerts,
    semanticQuality: diagnostics.semanticQuality,
    rows,
  };
}

export async function extractNativePdfChunk(request: PdfChunkRequest): Promise<void> {
  let document: PdfiumDocument | undefined;
  const rawHandle = await open(`${request.shardPrefix}.raw`, 'wx', 0o600);
  const diagHandle = await open(`${request.shardPrefix}.diag`, 'wx', 0o600);
  const viewHandle = await open(`${request.shardPrefix}.view`, 'wx', 0o600);
  const mapHandle = await open(`${request.shardPrefix}.map`, 'wx', 0o600);
  const metaHandle = await open(`${request.shardPrefix}.meta`, 'wx', 0o600);
  try {
    const bytes = new Uint8Array(request.sharedBytes);
    document = await openPdfiumDocument(bytes, undefined, request.skipDeclarations ? null : undefined);
    let viewBytes = 0;
    let artifactBytes = 0;
    let rawBuf = '', diagBuf = '', viewBuf = '', mapBuf = '';
    const metas: ShardPageMeta[] = [];
    for (let number = request.startPage; number <= request.endPage; number++) {
      const record = await extractSinglePdfPage(document, number, request.projectionPolicy, request.maxXmlTextChars, request.maxPdfPageImages, request.placements);
      rawBuf += `,${record.rawJson}`;
      diagBuf += `,${record.diagJson}`;
      for (const [line, mapping] of record.rows) {
        viewBuf += `${line}\n`;
        const tail = JSON.stringify(mapping).slice(1);
        mapBuf += tail + '\n';
        artifactBytes += Buffer.byteLength(tail) + 1;
        viewBytes += Buffer.byteLength(line) + 1;
      }
      if (viewBytes > request.maxViewBytes) {
        throw pdfTextError('TOO_LARGE', 'PDF reading view exceeds its byte budget.');
      }
      artifactBytes += Buffer.byteLength(record.rawJson) + Buffer.byteLength(record.diagJson) + 2;
      if (artifactBytes + viewBytes > request.maxArtifactBytes) {
        throw pdfTextError('TOO_LARGE', 'PDF extracted artifacts exceed their byte budget.');
      }
      metas.push({
        page: record.page,
        images: record.images,
        visual: record.visual,
        counts: record.counts,
        alerts: record.alerts,
        semanticQuality: record.semanticQuality,
        lineCount: record.rows.length,
      });
      if (rawBuf.length >= outputBatchCharacters) { await rawHandle.writeFile(rawBuf, 'utf8'); rawBuf = ''; }
      if (diagBuf.length >= outputBatchCharacters) { await diagHandle.writeFile(diagBuf, 'utf8'); diagBuf = ''; }
      if (viewBuf.length >= outputBatchCharacters) { await viewHandle.writeFile(viewBuf, 'utf8'); viewBuf = ''; }
      if (mapBuf.length >= outputBatchCharacters) { await mapHandle.writeFile(mapBuf, 'utf8'); mapBuf = ''; }
    }
    if (rawBuf) await rawHandle.writeFile(rawBuf, 'utf8');
    if (diagBuf) await diagHandle.writeFile(diagBuf, 'utf8');
    if (viewBuf) await viewHandle.writeFile(viewBuf, 'utf8');
    if (mapBuf) await mapHandle.writeFile(mapBuf, 'utf8');
    const metadata = JSON.stringify(metas);
    if (artifactBytes + viewBytes + Buffer.byteLength(metadata) > request.maxArtifactBytes) {
      throw pdfTextError('TOO_LARGE', 'PDF extracted artifacts exceed their byte budget.');
    }
    await metaHandle.writeFile(metadata, 'utf8');
  } finally {
    try {
      document?.close();
    } finally {
      await Promise.allSettled([
        rawHandle.close(),
        diagHandle.close(),
        viewHandle.close(),
        mapHandle.close(),
        metaHandle.close(),
      ]);
    }
  }
}

function runChunkWorker(request: PdfChunkRequest): { worker: Worker; done: Promise<void> } {
  const worker = new Worker(distUrl('pdf-worker.js'), { workerData: request });
  const done = new Promise<void>((resolve, reject) => {
    let settled = false;
    worker.once('message', (message: { ok: boolean; error?: { code?: string; message?: string; details?: Record<string, unknown> } }) => {
      if (settled) return;
      settled = true;
      if (message?.ok) resolve();
      else reject(new DocumentError(message?.error?.code ?? 'DOCUMENT_PARSE_FAILED',
        message?.error?.message ?? 'PDF chunk worker failed.', { stage: 'pdf-text', ...(message?.error?.details ?? {}) }));
    });
    worker.once('error', error => {
      if (settled) return;
      settled = true;
      reject(error);
    });
    worker.once('exit', code => {
      if (settled) return;
      settled = true;
      if (code === 0) resolve();
      else reject(pdfTextError('PARSE_FAILED', `PDF chunk worker exited unexpectedly (${code}).`));
    });
  });
  return { worker, done };
}

export async function extractNativePdf(source: string, outputDir: string, config: PdfNativeConfig = {}, page?: number, expectedFingerprint?: string,
  pageCache?: PdfPageCache) {
  let document: PdfiumDocument | undefined, files: PdfNativeArtifacts | undefined, failedPage: number | null = null, checkedPages = 0;
  const activeWorkers: Worker[] = [];
  const shardPaths: string[] = [];
  try {
    const { maxInputBytes = DEFAULT_CONFIG.maxInputBytes, maxArtifactBytes = DEFAULT_CONFIG.maxArtifactBytes,
      maxDocumentPages = DEFAULT_CONFIG.maxDocumentPages } = config;
    const maxViewBytes = maxArtifactBytes;
    const maxXmlTextChars = maxArtifactBytes;
    const bytes = await readPdfiumSource(source, maxInputBytes, pdfTextStage);
    const backend = await nativePdfHealth(config);
    if (expectedFingerprint !== undefined && backend.pdfTextFingerprint !== expectedFingerprint) {
      throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'Native PDF text backend changed before extraction.', { stage: 'pdf-text', retryable: true });
    }
    const sourceSha256 = bufferSha256(bytes);
    document = await openPdfiumDocument(bytes, undefined, pageCache && (input => pageCache.open(input, sourceSha256)));
    const pageCount = document.pageCount;
    if (!Number.isSafeInteger(pageCount) || pageCount < 1) throw pdfTextError('CORRUPT', 'PDF has no physical pages.');
    if (page === undefined && pageCount > maxDocumentPages) {
      throw pdfTextError('TOO_LARGE', 'Whole PDF exceeds the document page budget. Select a page or page image.');
    }
    if (page !== undefined && (!Number.isSafeInteger(page) || page < 1 || page > pageCount)) {
      throw pdfTextError('PAGE_OUT_OF_RANGE', `Page must be from 1 to ${pageCount}.`);
    }
    const structure = document.structure ? document.structure(config)
      : { bookmarks: [], annotations: [], incomplete: true as const };
    const placements = annotationPlacements(structure);
    const maxPdfPageImages = config.maxPdfPageImages ?? Number.MAX_SAFE_INTEGER;
    const selection = page === undefined ? { kind: 'all' } : { kind: 'pages', pages: [page] };
    files = await PdfNativeArtifacts.create(outputDir, maxArtifactBytes, maxViewBytes);
    const rawPrefix = JSON.stringify({ pageCount, selection }).slice(0, -1);
    await files.append(names.raw, `${rawPrefix},"pages":[`);
    await files.append(names.sourceMap, '{"lines":[');
    await files.append(names.diagnostics, '{"pages":[');

    const entries: PageIndexEntry[] = [];
    const alerts: (PdfDiagnosticAlert & { page: number })[] = [];
    let semanticQuality: PdfSemanticQuality = 'not-verified';
    let counts: PdfCharacterCounts | undefined;
    let totalLines = 0;

    const commitPage = async (record: ExtractedPageRecord) => {
      if (!counts) counts = { ...record.counts };
      else for (const key of Object.keys(counts) as (keyof PdfCharacterCounts)[]) counts[key] += record.counts[key];
      if (record.semanticQuality === 'known-loss') semanticQuality = 'known-loss';
      for (const alert of record.alerts) alerts.push({ page: record.page, ...alert });
      const delimiter = checkedPages ? ',' : '';
      await files!.append(names.raw, `${delimiter}${record.rawJson}`);
      await files!.append(names.diagnostics, `${delimiter}${record.diagJson}`);
      const startLine = totalLines + 1;
      totalLines = await appendReading(files!, record.rows, totalLines);
      entries.push({
        page: record.page,
        images: record.images,
        visual: record.visual,
        markerLine: startLine,
        startLine,
        endLine: totalLines,
        readingRange: { startLine, endLine: totalLines },
        marker: { text: `[page ${record.page}]`, origin: 'generated', reason: 'page-marker' },
        sourceTextArtifact: names.raw,
        sourceTextPointer: `/pages/${checkedPages}/text`,
        mapping: 'physical-page-only',
      });
      checkedPages++;
    };

    const parallelism = page === undefined ? pdfParallelism(pageCount, config) : 1;

    if (parallelism >= 2) {
      const sharedBytes = new SharedArrayBuffer(bytes.byteLength);
      new Uint8Array(sharedBytes).set(bytes);
      const chunkSize = Math.ceil(pageCount / parallelism);
      const chunks: { startPage: number; endPage: number; shardPrefix?: string; done?: Promise<void> }[] = [];
      for (let index = 0; index < parallelism; index++) {
        const startPage = index * chunkSize + 1;
        const endPage = Math.min(pageCount, (index + 1) * chunkSize);
        if (startPage > endPage) break;
        if (index === 0) {
          chunks.push({ startPage, endPage });
        } else {
          const shardPrefix = join(outputDir, `.chunk-${index}`);
          for (const ext of ['.raw', '.diag', '.view', '.map', '.meta']) shardPaths.push(`${shardPrefix}${ext}`);
          const launched = runChunkWorker({
            mode: 'pdf-chunk',
            ...(placements.size && { placements: new Map([...placements].filter(([n]) => n >= startPage && n <= endPage)) }),
            recoveryMode: currentRecoveryMode(),
            sharedBytes,
            startPage,
            endPage,
            shardPrefix,
            skipDeclarations: document.hasDeclarationSource === false,
            projectionPolicy: backend.projectionPolicy,
            maxXmlTextChars, maxPdfPageImages,
            maxArtifactBytes,
            maxViewBytes,
          });
          activeWorkers.push(launched.worker);
          chunks.push({ startPage, endPage, shardPrefix, done: launched.done });
        }
      }
      const firstChunk = chunks[0]!;
      for (let number = firstChunk.startPage; number <= firstChunk.endPage; number++) {
        failedPage = number;
        await commitPage(await extractSinglePdfPage(document, number, backend.projectionPolicy, maxXmlTextChars, maxPdfPageImages, placements));
      }
      document.close();
      document = undefined;
      const pipeFile = async (sourcePath: string, target: typeof names.raw | typeof names.diagnostics | typeof names.view) => {
        const stream = createReadStream(sourcePath, { encoding: 'utf8', highWaterMark: 256 * 1024 });
        try {
          for await (const piece of stream) {
            await files!.append(target, piece as string);
          }
        } finally {
          stream.destroy();
        }
      };
      for (const chunk of chunks.slice(1)) {
        failedPage = chunk.startPage;
        await chunk.done;
        const prefix = chunk.shardPrefix!;
        const metas = JSON.parse(await readFile(`${prefix}.meta`, 'utf8')) as ShardPageMeta[];
        await pipeFile(`${prefix}.raw`, names.raw);
        await pipeFile(`${prefix}.diag`, names.diagnostics);
        await pipeFile(`${prefix}.view`, names.view);
        const mapStream = createReadStream(`${prefix}.map`, { encoding: 'utf8', highWaterMark: 256 * 1024 });
        const mapReader = createInterface({ input: mapStream, crlfDelay: Infinity });
        let mapBatch = '';
        let mapLines = 0;
        try {
          for await (const tail of mapReader) {
            if (!tail) continue;
            mapBatch += `${totalLines ? ',' : ''}{"line":${++totalLines},${tail}`;
            mapLines++;
            if (mapBatch.length >= outputBatchCharacters) {
              await files.append(names.sourceMap, mapBatch);
              mapBatch = '';
            }
          }
          if (mapBatch) await files.append(names.sourceMap, mapBatch);
        } finally {
          mapReader.close();
          mapStream.destroy();
        }
        let cursor = totalLines - mapLines;
        for (const meta of metas) {
          failedPage = meta.page;
          if (!counts) counts = { ...meta.counts };
          else for (const key of Object.keys(counts) as (keyof PdfCharacterCounts)[]) counts[key] += meta.counts[key];
          if (meta.semanticQuality === 'known-loss') semanticQuality = 'known-loss';
          for (const alert of meta.alerts) alerts.push({ page: meta.page, ...alert });
          const startLine = cursor + 1;
          cursor += meta.lineCount;
          entries.push({
            page: meta.page,
            images: meta.images,
            visual: meta.visual,
            markerLine: startLine,
            startLine,
            endLine: cursor,
            readingRange: { startLine, endLine: cursor },
            marker: { text: `[page ${meta.page}]`, origin: 'generated', reason: 'page-marker' },
            sourceTextArtifact: names.raw,
            sourceTextPointer: `/pages/${checkedPages}/text`,
            mapping: 'physical-page-only',
          });
          checkedPages++;
        }
      }
    } else {
      for (let number = page ?? 1; number <= (page ?? pageCount); number++) {
        failedPage = number;
        await commitPage(await extractSinglePdfPage(document, number, backend.projectionPolicy, maxXmlTextChars, maxPdfPageImages, placements));
      }
      document.close();
      document = undefined;
    }
    await files.append(names.raw, ']}');
    await files.append(names.sourceMap, `],"totalLines":${totalLines}}`);
    const summary = JSON.stringify({ semanticQuality, counts, alerts }).slice(1);
    await files.append(names.diagnostics, `],${summary}`);
    await files.append(names.pageIndex, JSON.stringify({ pageCount, totalLines, selection, pages: entries, structure }));

    const metadata = { format: 'pdf', representation, sealed: true, processing: 'complete', sourceSha256,
      parserFingerprint: backend.pdfTextFingerprint, pdfTextFingerprint: backend.pdfTextFingerprint,
      pageCount, page: page ?? null, selection, totalLines, warnings: [] as string[], locationKind: 'physical-page',
      projectionPolicy: backend.projectionPolicy, textPolicy: backend.textPolicy,
      coverage: { processedUnits: entries.length, totalUnits: entries.length, processing: 'complete', semanticQuality } };
    await files.append(names.manifest, JSON.stringify({ ...metadata, artifacts: files.inventory() }));
    await files.publish();
    return { ...metadata, artifacts: names };
  } catch (error) {
    const original = error instanceof DocumentError ? error
      : memoryFailure(error) ?? pdfTextError('PARSE_FAILED', 'Native PDF text extraction failed before publishing a complete reading.');
    const failure = new DocumentError(original.code, original.message, { stage: original.stage, retryable: original.retryable,
      ...original.details, failedPage, checkedPages });
    failure.cause = error;
    throw failure;
  } finally {
    await Promise.allSettled(activeWorkers.map(worker => worker.terminate()));
    await Promise.allSettled(shardPaths.map(path => rm(path, { force: true })));
    try {
      document?.close();
    } finally {
      await files?.dispose();
    }
  }
}
