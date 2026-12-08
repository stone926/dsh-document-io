import { createHash } from 'node:crypto';
import { readFile, readdir } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError, memoryFailure } from './errors.js';
import { resolvedPackage } from './package-identity.js';
import { PDF_NATIVE_ARTIFACTS as names, PdfNativeArtifacts } from './pdf-native-artifacts.js';
import { PDF_DECLARATION_PACKAGE, pdfDeclarationDistribution, pdfDeclarationPackageEntry } from './pdf-native-declaration-package.js';
import { hasInvalidUtf16, pdfPageDiagnostics } from './pdf-native-diagnostics.js';
import type { PdfCharacterCounts, PdfDiagnosticAlert, PdfSemanticQuality } from './pdf-native-diagnostics.js';
import { layoutNativePdfPage } from './pdf-native-layout.js';
import { pdfProjectionPolicy } from './pdf-native-policy.js';
import type { PdfNativeConfig } from './pdf-native-policy.js';
import { projectNativePdfPage } from './pdf-native-projection.js';
import type { PdfLineMapping } from './pdf-native-projection.js';
import { decodePdfPua, pdfPuaPolicy } from './pdf-native-pua.js';
import { pdfRasterRegions } from './pdf-native-raster-regions.js';
import { collectHorizontalStyleRules } from './pdf-native-inline-styles.js';
import { analyzePdfVisualCoverage, framedPdfFigures } from './pdf-native-visual-coverage.js';
import { pdfRuledTable, pdfTableSourceRange } from './pdf-native-ruled-table.js';
import { exactPageCharacters, normalizePdfWrapHyphens, pdfDeclarationLines, pdfSourceLines, pdfWhitespaceOnly } from './pdf-native-source.js';
import { openPdfiumDocument } from './pdfium-engine.js';
import type { PdfiumDocument } from './pdfium-engine.js';
import { readPdfiumSource } from './pdfium-engine-document.js';
import { pdfiumRuntime, pdfTextStage } from './pdfium-engine-runtime.js';
import { SYMBOL_MAPS_FILE } from './symbol-maps.js';
import { ADOBE_GLYPH_LIST_FILE } from './font-pua.js';

export type { PdfNativeConfig } from './pdf-native-policy.js';

const representation = 'pdf-document-text-v1';
const pdfTextError = (code: string, message: string) => new DocumentError(`DOCUMENT_${code}`, message, { stage: 'pdf-text' });
const outputBatchCharacters = 32 * 1024;
const TEXT_SCHEMA = 'pdf-native-text-v1';
const bufferSha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

async function implementationDigest() {
  const directory = new URL('./', import.meta.url);
  const modules = (await readdir(directory)).filter(name => /^(?:pdf-worker|pdf-native-.+|pdfium-engine(?:-.+)?|pdfium-(?:wasm|linux)-fonts|pdfium-system-font-files|font-(?:sfnt|charset|catalog|pua(?:-.+)?|cmap|post|glyph-names)|symbol-maps)\.js$/.test(name)).sort();
  const hash = createHash('sha256');
  for (const name of modules) hash.update(`${name}\0`).update(await readFile(new URL(name, directory)));
  const parser = await resolvedPackage(PDF_DECLARATION_PACKAGE, fileURLToPath(pdfDeclarationPackageEntry()));
  if (!parser || parser.version !== '2.11.1') throw pdfTextError('BACKEND_UNAVAILABLE', 'PDF source parser package metadata is unavailable or the version is unsupported. Reinstall the document plugin and its dependencies.');
  const distribution = await readFile(pdfDeclarationDistribution()).catch(error => {
    throw memoryFailure(error) ?? pdfTextError('BACKEND_UNAVAILABLE', 'PDF source parser distribution is unavailable. Reinstall the document plugin and its dependencies.');
  });
  hash.update(`${PDF_DECLARATION_PACKAGE}\0${parser.version}\0`).update(distribution);
  hash.update('symbol_maps.json\0').update(await readFile(SYMBOL_MAPS_FILE));
  hash.update('adobe-glyph-list.json\0').update(await readFile(ADOBE_GLYPH_LIST_FILE));
  return hash.digest('hex');
}

let implementation: Promise<string> | undefined;

export async function nativePdfHealth(config: PdfNativeConfig = {}) {
  const projectionPolicy = pdfProjectionPolicy(config);
  const [runtime, code] = await Promise.all([pdfiumRuntime(), implementation ??= implementationDigest().catch(error => {
    implementation = undefined;
    throw error;
  })]);
  const textPolicy = { version: TEXT_SCHEMA, extractor: 'pdfium', method: 'FPDFText_GetText', sort: false,
    declarations: 'pdf-source-declarations-v1', rasterRegions: 'bounded soft-mask geometry near native text',
    missingRangeGlyphs: 'recover indexed Unicode or mark unknown', clip: 'page and graphics-state bounds, including rotated pages',
    order: 'evidenced-framed-panels-horizontal-flow-numbered-list-or-native-body-with-evidenced-marginal-lines', puaPolicy: pdfPuaPolicy(),
    layout: 'independently framed panels in row-major order; evidenced single horizontal flow or aligned numbered list in vertical order; evidenced horizontal Chinese glyph order; filled-rule table grid; evidenced marginal metadata separated' };
  const versions = { node: process.versions.node, pdfium: runtime.identity };
  const fingerprint = createHash('sha256').update(JSON.stringify({ versions, runtime: { platform: process.platform, machine: process.arch,
    fontPolicy: runtime.fontPolicy },
    code, textPolicy, projectionPolicy })).digest('hex');
  return { versions, pdfTextFingerprint: fingerprint, parseFingerprint: fingerprint, serializerVersion: projectionPolicy.version,
    textPolicy, projectionPolicy, backend: 'pdf-text', representation };
}

interface PageIndexEntry {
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

export async function extractNativePdf(source: string, outputDir: string, config: PdfNativeConfig = {}, page?: number, expectedFingerprint?: string) {
  let document: PdfiumDocument | undefined, files: PdfNativeArtifacts | undefined, failedPage: number | null = null, checkedPages = 0;
  try {
    const { maxInputBytes = DEFAULT_CONFIG.maxInputBytes, maxArtifactBytes = DEFAULT_CONFIG.maxArtifactBytes,
      maxViewBytes = DEFAULT_CONFIG.maxViewBytes, maxDocumentPages = DEFAULT_CONFIG.maxDocumentPages,
      maxXmlTextChars = DEFAULT_CONFIG.maxXmlTextChars } = config;
    const bytes = await readPdfiumSource(source, maxInputBytes, pdfTextStage);
    const backend = await nativePdfHealth(config);
    if (expectedFingerprint !== undefined && backend.pdfTextFingerprint !== expectedFingerprint) {
      throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'Native PDF text backend changed before extraction.', { stage: 'pdf-text', retryable: true });
    }
    const sourceSha256 = bufferSha256(bytes);
    document = await openPdfiumDocument(bytes);
    const pageCount = document.pageCount;
    if (!Number.isSafeInteger(pageCount) || pageCount < 1) throw pdfTextError('CORRUPT', 'PDF has no physical pages.');
    if (page === undefined && pageCount > maxDocumentPages) {
      throw pdfTextError('TOO_LARGE', 'Whole PDF exceeds the document page budget. Select a page or page image.');
    }
    if (page !== undefined && (!Number.isSafeInteger(page) || page < 1 || page > pageCount)) {
      throw pdfTextError('PAGE_OUT_OF_RANGE', `Page must be from 1 to ${pageCount}.`);
    }
    const selection = page === undefined ? { kind: 'all' } : { kind: 'pages', pages: [page] };
    files = await PdfNativeArtifacts.create(outputDir, maxArtifactBytes, maxViewBytes);
    const rawPrefix = JSON.stringify({ schema: TEXT_SCHEMA, pageCount, selection }).slice(0, -1);
    await files.append(names.raw, `${rawPrefix},"pages":[`);
    await files.append(names.sourceMap, '{"schema":"pdf-source-map-v1","lines":[');
    await files.append(names.diagnostics, '{"schema":"pdf-text-diagnostics-v1","pages":[');

    const entries: PageIndexEntry[] = [];
    const alerts: (PdfDiagnosticAlert & { page: number })[] = [];
    let semanticQuality: PdfSemanticQuality = 'not-verified';
    let counts: PdfCharacterCounts | undefined;
    let totalLines = 0;
    for (let number = page ?? 1; number <= (page ?? pageCount); number++) {
      failedPage = number;
      const native = await document.readPage(number, maxXmlTextChars);
      if (typeof native.text !== 'string') throw pdfTextError('PARSE_FAILED', 'Native PDF text extraction returned invalid text.');
      const logical = native.logical;
      const basePage = logical ? { ...native, text: logical.text, characters: logical.characters } : native;
      const declarations = logical?.declarations ?? [];
      const wrapHyphens = normalizePdfWrapHyphens(basePage.text, exactPageCharacters(basePage), declarations);
      const projectedPage = wrapHyphens.lines.size
        ? { ...basePage, text: wrapHyphens.text, characters: wrapHyphens.characters! }
        : basePage;
      const characters = exactPageCharacters(projectedPage);
      const logicalLines = pdfSourceLines(projectedPage.text);
      const declaredEmpty = declarations.length > 0 && pdfWhitespaceOnly(projectedPage.text)
        && declarations.some(declaration => declaration.kind === 'ActualText');
      const declarationLines = pdfDeclarationLines(projectedPage.text, logicalLines, declarations);
      const pua = decodePdfPua(projectedPage.text, characters);
      const { layout, audit } = layoutNativePdfPage(projectedPage, logicalLines, characters, declarationLines);
      const rasterRegions = pdfRasterRegions(native, characters, layout);
      let table = layout && !layout.panels && characters && native.filledRules
        ? pdfRuledTable(native.filledRules, characters, logicalLines, Math.min(backend.projectionPolicy.lineWidth, backend.projectionPolicy.maxLineChars))
        : undefined;
      if (table && layout) {
        const [start, end] = pdfTableSourceRange(table);
        const slot = layout.order.indexOf(start);
        if (slot < 0 || layout.order.slice(slot, slot + end - start).some((line, index) =>
          line !== start + index || layout.lines.get(line)?.contentLayer !== 'body')) table = undefined;
      }
      if (table) {
        audit.tableRows = table.length;
        audit.boundary += ' Complete filled rules and glyph positions establish table rows and cells.';
      }
      const mappingErrors = projectedPage.characters.reduce((total, character) => total + Number(character.unicodeMapError && !hasInvalidUtf16(character.text)), 0);
      const diagnostics = pdfPageDiagnostics(projectedPage.text, number, pua.audit, audit, mappingErrors, native.declarationIssues, declaredEmpty);
      const visualCoverage = analyzePdfVisualCoverage(native, characters, diagnostics.counts.nonWhitespaceCharacters, rasterRegions);
      const figures = table ? undefined : framedPdfFigures(native, layout);
      if (native.fontTrustIssues?.length) {
        diagnostics.alerts.push({
          code: 'PDF_FONT_ENCODING_UNVERIFIED',
          count: native.fontTrustIssues.length,
          message: 'One or more fonts on this page have unverified or corrupt Unicode encoding mappings; extracted characters may be garbled. Verify the page image.',
        });
        diagnostics.semanticQuality = 'known-loss';
      }
      if (visualCoverage?.sparseOverImagePercent !== undefined) {
        diagnostics.alerts.push({
          code: 'PDF_SPARSE_TEXT_OVER_IMAGE',
          params: { percent: visualCoverage.sparseOverImagePercent },
          message: `Page has a full-page image (${visualCoverage.sparseOverImagePercent}% of page) with little extracted text; inspect the page image.`,
        });
      }
      if (visualCoverage?.scannedTextLayer) {
        diagnostics.alerts.push({
          code: 'PDF_SCANNED_TEXT_LAYER',
          severity: 'info',
          message: 'This page combines a full-page scan image with an embedded OCR text layer; verify critical symbols, digits, and handwriting against the page image.',
        });
      }
      if (rasterRegions.length) {
        diagnostics.alerts.push({
          code: 'PDF_VISUAL_GRAPHICS_PRESENT',
          severity: 'info',
          count: rasterRegions.length,
          message: `Masked raster visual graphics (${rasterRegions.length} region(s)) appear outside the extracted text layer. Inspect the page image.`,
        });
      } else if (visualCoverage?.embeddedVisualCount) {
        diagnostics.alerts.push({
          code: 'PDF_VISUAL_GRAPHICS_PRESENT',
          severity: 'info',
          count: visualCoverage.embeddedVisualCount,
          message: `Embedded visual graphics (${visualCoverage.embeddedVisualCount} image(s)) appear on this page outside the text layer. Inspect the page image.`,
        });
      } else if (figures?.length) {
        diagnostics.alerts.push({
          code: 'PDF_VISUAL_GRAPHICS_PRESENT',
          severity: 'info',
          count: figures.length,
          message: 'Drawn frames contain source text and embedded graphics. Inspect the page image.',
        });
      }
      if (!counts) counts = { ...diagnostics.counts };
      else for (const key of Object.keys(counts) as (keyof PdfCharacterCounts)[]) counts[key] += diagnostics.counts[key];
      if (diagnostics.semanticQuality === 'known-loss') semanticQuality = 'known-loss';
      for (const alert of diagnostics.alerts) alerts.push({ page: number, ...alert });

      const delimiter = checkedPages ? ',' : '';
      const rawVisualCoverage = visualCoverage && (visualCoverage.sparseOverImagePercent !== undefined || visualCoverage.embeddedVisualCount !== undefined)
        ? {
          ...(visualCoverage.sparseOverImagePercent !== undefined ? { sparseOverImagePercent: visualCoverage.sparseOverImagePercent } : {}),
          ...(visualCoverage.embeddedVisualCount !== undefined ? { embeddedVisualCount: visualCoverage.embeddedVisualCount } : {}),
        }
        : undefined;
      await files.append(names.raw, `${delimiter}${JSON.stringify({ page: number, text: projectedPage.text,
        ...(projectedPage.text !== native.text && { nativeText: native.text }),
        ...(declarations.length && { declarations }),
        ...(wrapHyphens.offsets.length && { wrapHyphenOffsets: wrapHyphens.offsets }),
        ...(rasterRegions.length && { rasterRegions }),
        ...(native.fontTrustIssues?.length && { fontTrustIssues: native.fontTrustIssues }),
        ...(rawVisualCoverage && { visualCoverage: rawVisualCoverage }),
        ...(figures && { figureFrames: figures.map(figure => figure.bbox) }), diagnostics })}`);
      await files.append(names.diagnostics, `${delimiter}${JSON.stringify(diagnostics)}`);
      const startLine = totalLines + 1;
      const horizontalStyleRules = collectHorizontalStyleRules(native.filledRules, native.strokedHorizontalRules);
      totalLines = await appendReading(files, projectNativePdfPage(pua.text, number, backend.projectionPolicy, pua.audit, layout, declarationLines, declaredEmpty, table,
        rasterRegions, characters, visualCoverage, horizontalStyleRules, native.width, figures, wrapHyphens.lines), totalLines);
      entries.push({ page: number, markerLine: startLine, startLine, endLine: totalLines, readingRange: { startLine, endLine: totalLines },
        marker: { text: `[page ${number}]`, origin: 'generated', reason: 'page-marker' }, sourceTextArtifact: names.raw,
        sourceTextPointer: `/pages/${checkedPages}/text`, mapping: 'physical-page-only' });
      checkedPages++;
    }
    document.close();
    document = undefined;
    await files.append(names.raw, ']}');
    await files.append(names.sourceMap, `],"totalLines":${totalLines}}`);
    const summary = JSON.stringify({ semanticQuality, counts, alerts }).slice(1);
    await files.append(names.diagnostics, `],${summary}`);
    await files.append(names.pageIndex, JSON.stringify({ schema: 'pdf-page-index-v1', pageCount, totalLines, selection, pages: entries }));

    const metadata = { format: 'pdf', representation, sealed: true, processing: 'complete', sourceSha256,
      parserFingerprint: backend.pdfTextFingerprint, pdfTextFingerprint: backend.pdfTextFingerprint, serializerVersion: backend.serializerVersion,
      pageCount, page: page ?? null, selection, totalLines, warnings: [] as string[], locationKind: 'physical-page',
      projectionPolicy: backend.projectionPolicy, textPolicy: backend.textPolicy,
      coverage: { processedUnits: entries.length, totalUnits: entries.length, processing: 'complete', semanticQuality } };
    await files.append(names.manifest, JSON.stringify({ schema: 'pdf-native-manifest-v1', ...metadata, artifacts: files.inventory() }));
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
    try {
      document?.close();
    } finally {
      await files?.dispose();
    }
  }
}
