import { createHash } from 'node:crypto';
import { mkdir, readFile, readdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { DEFAULT_CONFIG, DEFAULT_HOST_MAX_READ_IMAGES, MAX_RENDER_DPI, MIN_RENDER_DPI } from './config.js';
import { PDF_PHYSICAL_MAX_DIMENSION } from './pdf-native-policy.js';
import { DocumentError, type DocumentErrorOptions } from './errors.js';
import { ENTIRE_DOCUMENT, resolvePages, type PageSelection } from './view/pages.js';
import { openPdfiumDocumentHandle, readPdfiumSource } from './pdfium-engine-document.js';
import { pdfiumRuntime, pdfRasterStage, type PdfiumRuntime } from './pdfium-engine-runtime.js';
import { rasterizePdfiumPage } from './pdfium-raster-bitmap.js';
import type { PdfRasterCrop } from './pdfium-raster-geometry.js';
import type { DocumentConfig } from './service-types.js';
import { requireSharp } from './sharp-runtime.js';
import { SYMBOL_MAPS_FILE } from './symbol-maps.js';

export type { PdfRasterCrop } from './pdfium-raster-geometry.js';
export type PdfRasterConfig = Partial<Pick<DocumentConfig,
  'maxInputBytes' | 'maxDocumentPages' | 'renderDpi' | 'maxImagePixels' | 'maxImageBytes'>> & {
  maxImageDimension?: number;
};

const inspectStage = { ...pdfRasterStage, stage: 'inspect' };
const image = 'page.png';

function positive(value: number | undefined, key: string, fallback: number, maximum = Number.MAX_SAFE_INTEGER, stage: DocumentErrorOptions = pdfRasterStage, minimum = 1) {
  if (value === undefined) return fallback;
  if (!Number.isSafeInteger(value) || value < minimum || value > maximum) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', `${key} must be an integer between ${minimum} and ${maximum}.`, stage);
  }
  return value;
}

function rasterLimits(config: PdfRasterConfig) {
  return {
    dpi: positive(config.renderDpi, 'renderDpi', DEFAULT_CONFIG.renderDpi, MAX_RENDER_DPI, pdfRasterStage, MIN_RENDER_DPI),
    pixels: positive(config.maxImagePixels, 'maxImagePixels', DEFAULT_CONFIG.maxImagePixels),
    dimension: positive(config.maxImageDimension, 'maxImageDimension', PDF_PHYSICAL_MAX_DIMENSION),
    bytes: positive(config.maxImageBytes, 'maxImageBytes', DEFAULT_CONFIG.maxImageBytes),
  };
}

async function implementationDigest() {
  const directory = new URL('./', import.meta.url);
  const modules = (await readdir(directory)).filter(name => /^(?:pdf-worker|pdfium-(?:engine|raster)(?:-.+)?|pdfium-(?:wasm|linux)-fonts|pdfium-system-font-files|font-(?:sfnt|cmap|charset|catalog)|symbol-maps|sharp-runtime)\.js$/.test(name)).sort();
  const hash = createHash('sha256');
  for (const name of modules) hash.update(`${name}\0`).update(await readFile(new URL(name, directory)));
  hash.update(await readFile(SYMBOL_MAPS_FILE));
  return hash.digest('hex');
}

let implementation: Promise<string> | undefined;

function pdfiumHealth(runtime: PdfiumRuntime) {
  const { fontPolicy } = runtime;
  const warnings = fontPolicy.missing?.length ?
    [`PDFium could not discover installed system fallback fonts for ${fontPolicy.missing.join(', ')}.`] : [];
  return { versions: { node: process.versions.node, pdfium: runtime.identity }, fontPolicy, warnings };
}

async function rasterBackend(limits: ReturnType<typeof rasterLimits>, stage: 'health' | 'render') {
  const sharp = requireSharp({ ...pdfRasterStage, stage });
  const [runtime, code] = await Promise.all([
    pdfiumRuntime(pdfRasterStage),
    implementation ??= implementationDigest().catch(error => { implementation = undefined; throw error; }),
  ]);
  const { versions: pdfiumVersions, fontPolicy, warnings } = pdfiumHealth(runtime);
  const versions = { ...pdfiumVersions, sharp: sharp.versions };
  const renderFingerprint = createHash('sha256').update(JSON.stringify({ versions, os: process.platform, arch: process.arch,
    code, fontPolicy, limits })).digest('hex');
  return { sharp, health: { versions, renderFingerprint, fontPolicy, warnings, backend: pdfRasterStage.backend } };
}

export async function nativePdfRasterHealth(config: PdfRasterConfig = {}) {
  return (await rasterBackend(rasterLimits(config), 'health')).health;
}

export async function nativePdfInspectHealth() {
  return { ...pdfiumHealth(await pdfiumRuntime(inspectStage)), backend: inspectStage.backend };
}

export async function inspectNativePdf(source: string, config: PdfRasterConfig = {}, pageLimit = true) {
  if (typeof pageLimit !== 'boolean') throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'pageLimit must be a boolean.', inspectStage);
  const maxInputBytes = positive(config.maxInputBytes, 'maxInputBytes', DEFAULT_CONFIG.maxInputBytes, Number.MAX_SAFE_INTEGER, inspectStage);
  const maxPages = positive(config.maxDocumentPages, 'maxDocumentPages', DEFAULT_CONFIG.maxDocumentPages, Number.MAX_SAFE_INTEGER, inspectStage);
  const bytes = await readPdfiumSource(source, maxInputBytes, inspectStage);
  const document = await openPdfiumDocumentHandle(bytes, inspectStage);
  try {
    if (pageLimit && document.pageCount > maxPages) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Document exceeds the page limit.', inspectStage);
    }
    return { format: 'pdf', pageCount: document.pageCount, locationKind: 'physical-page', warnings: [] };
  } finally { document.close(); }
}

async function encodePng(sharp: ReturnType<typeof requireSharp>,
  bitmap: ReturnType<typeof rasterizePdfiumPage>, limits: ReturnType<typeof rasterLimits>) {
  const { pixels, channels } = bitmap;
  let { width, height } = bitmap;
  const raw = { width, height, channels };
  for (let attempt = 0; attempt < 12; attempt++) {
    const pipeline = sharp(pixels, { raw, limitInputPixels: limits.pixels }).removeAlpha();
    if (width !== raw.width || height !== raw.height) pipeline.resize({ width, height, fit: 'fill' });
    const png = await pipeline.png({ compressionLevel: 6 }).toBuffer();
    if (png.byteLength <= limits.bytes) return { png, width, height };
    if (width === 1 && height === 1) break;
    const scale = Math.min(0.8, Math.sqrt(limits.bytes / png.byteLength) * 0.95);
    width = Math.max(1, Math.floor(width * scale));
    height = Math.max(1, Math.floor(height * scale));
  }
  throw new DocumentError('DOCUMENT_TOO_LARGE', 'Page image cannot fit the attachment byte budget.', pdfRasterStage);
}

export async function renderNativePdfPage(source: string, outputDir: string, config: PdfRasterConfig = {},
  requestedPage?: number, crop?: PdfRasterCrop, expectedFingerprint?: string, expectedPageCount?: number) {
  if (requestedPage !== undefined) positive(requestedPage, 'page', 1);
  if (expectedPageCount !== undefined) positive(expectedPageCount, 'expectedPageCount', 1);
  const maxInputBytes = positive(config.maxInputBytes, 'maxInputBytes', DEFAULT_CONFIG.maxInputBytes);
  const limits = rasterLimits(config);
  const { sharp, health: { renderFingerprint } } = await rasterBackend(limits, 'render');
  if (expectedFingerprint !== undefined && expectedFingerprint !== renderFingerprint) {
    throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'PDF renderer identity changed before rendering.', { ...pdfRasterStage, retryable: true });
  }
  try {
    const bytes = await readPdfiumSource(source, maxInputBytes, pdfRasterStage);
    const sourceSha256 = createHash('sha256').update(bytes).digest('hex');
    const document = await openPdfiumDocumentHandle(bytes, pdfRasterStage);
    const { pageCount } = document;
    const page = requestedPage ?? 1;
    let bitmap: ReturnType<typeof rasterizePdfiumPage>;
    let warnings: string[];
    try {
      if (expectedPageCount !== undefined && pageCount !== expectedPageCount) {
        throw new DocumentError('DOCUMENT_PAGE_MAPPING_UNAVAILABLE', 'Provider PDF page count does not match the source slides.',
          { ...pdfRasterStage, stage: 'export-pdf', reason: 'page-mapping-unavailable', pageCount, expectedPageCount });
      }
      if (requestedPage === undefined && pageCount !== 1) {
        throw new DocumentError('DOCUMENT_PAGE_REQUIRED', `Document has ${pageCount} pages; specify page from 1 to ${pageCount}.`, pdfRasterStage);
      }
      if (page > pageCount) {
        throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', `Page must be from 1 to ${pageCount}.`, pdfRasterStage);
      }
      const draw = () => rasterizePdfiumPage(document, page, crop, limits);
      const painted = document.runtime.wasmFonts?.track(draw) ?? { value: draw(), warnings: [] };
      ({ value: bitmap, warnings } = painted);
    } finally { document.close(); }
    const { width, height, png } = await encodePng(sharp, bitmap, limits);
    await mkdir(outputDir, { recursive: true });
    await writeFile(join(outputDir, image), png, { flag: 'wx', mode: 0o600 });
    return { artifacts: { image }, page, pageCount, width, height, dpi: limits.dpi, crop: bitmap.crop, renderer: 'PDFium',
      warnings: [...new Set([...bitmap.warnings, ...warnings])], renderFingerprint, sourceSha256, pageKind: 'physical-page' };
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    throw new DocumentError('DOCUMENT_RENDER_FAILED', 'PDF page rendering failed.', pdfRasterStage);
  }
}

export async function renderNativePdfPages(
  source: string,
  outputDir: string,
  config: PdfRasterConfig = {},
  requestedPages: PageSelection = ENTIRE_DOCUMENT,
  {
    maxImages = DEFAULT_HOST_MAX_READ_IMAGES,
    maxTotalBytes = DEFAULT_CONFIG.maxArtifactBytes,
    expectedFingerprint,
    expectedPageCount,
  }: { maxImages?: number; maxTotalBytes?: number; expectedFingerprint?: string; expectedPageCount?: number } = {},
) {
  positive(maxImages, 'maxImages', DEFAULT_HOST_MAX_READ_IMAGES);
  positive(maxTotalBytes, 'maxTotalBytes', DEFAULT_CONFIG.maxArtifactBytes);
  if (expectedPageCount !== undefined) positive(expectedPageCount, 'expectedPageCount', 1);
  if (Array.isArray(requestedPages)) {
    if (!requestedPages.length) {
      throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'pages must select at least one page.', pdfRasterStage);
    }
    if (requestedPages.length > maxImages) {
      throw new DocumentError('DOCUMENT_TOO_LARGE',
        `Selected ${requestedPages.length} pages, exceeding the ${maxImages}-image limit per read. Specify fewer pages.`,
        pdfRasterStage);
    }
    for (const page of requestedPages) positive(page, 'page', 1);
  }
  const maxInputBytes = positive(config.maxInputBytes, 'maxInputBytes', DEFAULT_CONFIG.maxInputBytes);
  const limits = rasterLimits(config);
  const { sharp, health: { renderFingerprint } } = await rasterBackend(limits, 'render');
  if (expectedFingerprint !== undefined && expectedFingerprint !== renderFingerprint) {
    throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'PDF renderer identity changed before rendering.', { ...pdfRasterStage, retryable: true });
  }
  try {
    const bytes = await readPdfiumSource(source, maxInputBytes, pdfRasterStage);
    const sourceSha256 = createHash('sha256').update(bytes).digest('hex');
    const document = await openPdfiumDocumentHandle(bytes, pdfRasterStage);
    const { pageCount } = document;
    const artifacts: Record<string, string> = {};
    const renderedPages: { page: number; artifact: string; width: number; height: number; crop: ReturnType<typeof rasterizePdfiumPage>['crop']; warnings: string[] }[] = [];
    const aggregateWarnings = new Set<string>();
    let totalBytes = 0;
    try {
      if (expectedPageCount !== undefined && pageCount !== expectedPageCount) {
        throw new DocumentError('DOCUMENT_PAGE_MAPPING_UNAVAILABLE', 'Provider PDF page count does not match the source slides.',
          { ...pdfRasterStage, stage: 'export-pdf', reason: 'page-mapping-unavailable', pageCount, expectedPageCount });
      }
      const pages = resolvePages(requestedPages, pageCount, maxImages, 'render');
      const outOfRange = pages.find(page => page > pageCount);
      if (outOfRange !== undefined) {
        throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', `Page must be from 1 to ${pageCount}.`, pdfRasterStage);
      }
      await mkdir(outputDir, { recursive: true });
      for (const page of pages) {
        const draw = () => rasterizePdfiumPage(document, page, undefined, limits);
        const painted = document.runtime.wasmFonts?.track(draw) ?? { value: draw(), warnings: [] };
        const { width, height, png } = await encodePng(sharp, painted.value, limits);
        totalBytes += png.byteLength;
        if (totalBytes > maxTotalBytes) {
          throw new DocumentError('DOCUMENT_TOO_LARGE',
            `Rendered pages exceed the ${maxTotalBytes}-byte total image budget; select fewer pages or lower dpi.`,
            pdfRasterStage);
        }
        const artifact = `page-${page}.png`;
        await writeFile(join(outputDir, artifact), png, { flag: 'wx', mode: 0o600 });
        artifacts[artifact] = artifact;
        const pageWarnings = [...new Set([...painted.value.warnings, ...painted.warnings])];
        for (const warning of pageWarnings) aggregateWarnings.add(warning);
        renderedPages.push({ page, artifact, width, height, crop: painted.value.crop, warnings: pageWarnings });
      }
    } finally { document.close(); }
    return {
      artifacts,
      renderedPages,
      pageCount,
      dpi: limits.dpi,
      renderer: 'PDFium',
      warnings: [...aggregateWarnings],
      renderFingerprint,
      sourceSha256,
      pageKind: 'physical-page',
    };
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    throw new DocumentError('DOCUMENT_RENDER_FAILED', 'PDF page rendering failed.', pdfRasterStage);
  }
}
