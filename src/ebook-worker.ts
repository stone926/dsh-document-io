import { readerMemoryBytes } from './reader-thread.js';
import { parentPort, workerData as imageInput } from 'node:worker_threads';
import { withRecoveryMode } from './recovery-policy.js';
import { mkdir, open, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { EbookPacking, EBOOK_SOURCES } from './ebook/ebook-packing.js';
import { parseEbook, sectionIssue } from './ebook/ebook-parser.js';
import { DocumentError } from './errors.js';
import type { DocumentConfig } from './service-types.js';
import { extractEbookImages, normalizeEbookImage, type EbookImageManifest } from './ebook/ebook-images.js';
import { epubMediaCatalog } from './ebook/ebook-media.js';
import { extractEbookPackage } from './ebook/ebook-package.js';
import { collectEbookCssReferences } from './ebook/ebook-css-resources.js';
import { decodeEbookCss } from './ebook/ebook-text-encoding.js';
import { extractKindleFontResources } from './ebook/ebook-kindle-resources.js';
import { EBOOK_OMITTED_CONTENT, ebookScriptOnly, ebookWarningHasKnownLoss } from './ebook/ebook-warning-policy.js';
import { failurePayload, type EbookWorkerOperation } from './ebook/ebook-worker-failure.js';
import { withSharpOperation } from './image/sharp-runtime.js';
import { encodeAttachmentImage } from './image/attachment-image-encoder.js';
import { composeOverview } from './image/overview.js';

const JSON_FLUSH_BYTES = 64 * 1024;

async function writeJsonStreamed(
  filePath: string,
  value: Record<string, unknown>,
  remainingBytes: number,
  streamArrayKeys: ReadonlySet<string>,
): Promise<number> {
  const handle = await open(filePath, 'wx', 0o600);
  let chunks: string[] = [];
  let bufferedBytes = 0;
  let totalBytes = 0;
  const flush = async () => {
    if (!chunks.length) return;
    const text = chunks.join('');
    chunks = [];
    bufferedBytes = 0;
    await handle.writeFile(text, 'utf8');
  };
  const write = async (piece: string) => {
    const bytes = Buffer.byteLength(piece);
    totalBytes += bytes;
    if (totalBytes > remainingBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Electronic book artifact set exceeds its byte budget.');
    }
    chunks.push(piece);
    bufferedBytes += bytes;
    if (bufferedBytes >= JSON_FLUSH_BYTES) await flush();
  };
  try {
    await write('{');
    let firstProp = true;
    for (const [key, entry] of Object.entries(value)) {
      if (entry === undefined) continue;
      await write(`${firstProp ? '' : ','}${JSON.stringify(key)}:`);
      firstProp = false;
      if (Array.isArray(entry) && streamArrayKeys.has(key)) {
        await write('[');
        for (let i = 0; i < entry.length; i++) {
          await write(`${i ? ',' : ''}${JSON.stringify(entry[i])}`);
        }
        await write(']');
      } else {
        await write(JSON.stringify(entry));
      }
    }
    await write('}');
    await flush();
    return totalBytes;
  } catch (error) {
    await handle.close().catch(() => {});
    await rm(filePath, { force: true }).catch(() => {});
    throw error;
  } finally {
    await handle.close().catch(() => {});
  }
}

async function render(workerData: typeof imageInput) {
  if (workerData.targetMediaType) {
    const result = workerData.overview
      ? await composeOverview(workerData.overview, workerData.targetMediaType)
      : await encodeAttachmentImage(Buffer.from(workerData.image), workerData.targetMediaType, workerData.config, workerData.autoBackground);
    parentPort!.postMessage({ ok: true, result });
    return;
  }
  const dependencies = Object.fromEntries(Object.entries(workerData.dependencies as Record<string, Uint8Array>).map(([key, value]) => [key, Buffer.from(value)]));
  const result = await normalizeEbookImage(Buffer.from(workerData.image), workerData.config, { dependencies });
  parentPort!.postMessage({ ok: true, result: { image: result.bytes, width: result.width, height: result.height, frames: result.frames, orientation: result.orientation } });
}

export interface EbookRequest {
  source: string;
  outputDir: string;
  format: string;
  config: DocumentConfig;
  fingerprint: string;
  resourceDir: string;
  deferSourceImages: boolean;
}

async function parse({ source, outputDir, format, config, fingerprint, resourceDir, deferSourceImages }: EbookRequest) {
  const packing = new EbookPacking(config);
  await mkdir(outputDir, { recursive: true, mode: 0o700 });
  const packageAssets: EbookImageManifest = { assets: [], files: [], issues: [], bytes: 0 };
  const parsed = await parseEbook(source, format, config, resourceDir, packing, async (archive, metadata) => {
    await extractEbookPackage(archive, outputDir, packageAssets, config, metadata);
    return epubMediaCatalog(archive, packageAssets);
  });
  const { bytes: sourceBytes, archive } = parsed;
  const packageStyles = new Map<string, string>(), cssByFile = new Map<string, string>();
  for (const resource of packageAssets.resources ?? []) if (resource.mimeType === 'text/css') {
    let css: string;
    if (cssByFile.has(resource.path)) {
      css = cssByFile.get(resource.path)!;
    } else {
      const bytes = await readFile(join(outputDir, resource.path));
      css = decodeEbookCss(bytes).text;
      cssByFile.set(resource.path, css);
    }
    packageStyles.set(resource.href, css);
  }
  const css = collectEbookCssReferences(packing.assets, packageStyles, config);
  const fonts = format === 'epub' ? undefined : await extractKindleFontResources(sourceBytes, outputDir, [...new Set(css.map(reference => reference.source).filter(source => /^kindle:embed:/i.test(source)))], config);
  const fontSources = new Set(fonts?.resources.map(resource => resource.href) ?? []);
  const bodyCssBackgrounds = new Set(parsed.document.pictures.filter(p => p.cssBackground === true).map(p => JSON.stringify([p.section, p.href, p.source])));
  const declaredImages = css.filter(reference => !fontSources.has(reference.source)
    && !bodyCssBackgrounds.has(JSON.stringify([reference.section, reference.href, reference.source]))
    && /^(?:kindle:embed:|data:image\/)|\.(?:png|jpe?g|gif|webp|svg|tiff?|bmp)(?:[?#]|$)/i.test(reference.source));
  for (const reference of declaredImages) parsed.document.pictures.push({ ...reference, kind: 'img', usage: 'stylesheet', alt: 'Stylesheet image resource' });
  for (const poster of packing.assets.posters) parsed.document.pictures.push(poster);
  const images = await extractEbookImages({ deferSourceImages, bytes: sourceBytes, archive, format, assetDir: outputDir, config,
    references: parsed.document.pictures.flatMap((picture, index) => ['img', 'image', 'svg'].includes(String(picture.kind)) ? [{ key: String(index), source: String(picture.source ?? ''), href: String(picture.href ?? ''), section: Number(picture.section), alt: String(picture.alt ?? ''), ...(typeof picture.inlineSvg === 'string' ? { inlineSvg: picture.inlineSvg } : {}) }] : []) });
  const packageFiles = new Set(images.files.map(file => file.path));
  for (const file of packageAssets.files) if (!packageFiles.has(file.path)) { images.files.push(file); images.bytes += file.bytes; packageFiles.add(file.path); }
  images.issues.push(...packageAssets.issues);
  images.resources = packageAssets.resources; images.packageEntries = packageAssets.packageEntries;
  if (fonts) {
    const names = new Set(images.files.map(file => file.path));
    for (const file of fonts.files) if (!names.has(file.path)) { images.files.push(file); images.bytes += file.bytes; names.add(file.path); }
    images.resources = fonts.resources;
    for (const issue of fonts.issues) parsed.warnings.push(`EBOOK_FONT_RESOURCE: ${issue.source}: ${issue.code}: ${issue.message}`);
  }
  for (const asset of images.assets) parsed.document.pictures[Number(asset.key)]!.asset = asset;
  for (const issue of images.issues) {
    const picture = parsed.document.pictures[Number(issue.key)];
    if (picture) ((picture.imageIssues ??= []) as unknown[]).push(issue);
  }
  parsed.warnings = parsed.warnings.filter(warning => !warning.startsWith('EBOOK_VISUAL_CONTENT_OMITTED:'));
  const availableKeys = new Set(images.assets.filter(asset => asset.pngPath || asset.normalizationDeferred).map(asset => Number(asset.key)));
  let unavailable = 0, unavailableStylesheet = 0, mediaCount = 0, availableInReading = 0;
  for (const [index, picture] of parsed.document.pictures.entries()) {
    const section = picture.blockId ? parsed.document.sections[Number(picture.section) - 1] : undefined;
    if (['audio', 'video'].includes(String(picture.kind))) {
      if (picture.mediaRoute) continue;
      mediaCount++;
      if (section) sectionIssue(section, 'EBOOK_MEDIA_STATIC_PLACEHOLDER');
    } else if (availableKeys.has(index)) {
      if (picture.usage !== 'stylesheet') availableInReading++;
    } else if (['img', 'image', 'svg'].includes(String(picture.kind))) {
      if (picture.usage === 'stylesheet') unavailableStylesheet++;
      else {
        unavailable++;
        if (section) sectionIssue(section, 'EBOOK_IMAGE_UNAVAILABLE');
      }
    }
  }
  if (availableInReading) parsed.warnings.push('EBOOK_IMAGE_PIXELS_DEFERRED: Embedded image pixels are linked as separate resources; read their image URI to inspect them.');
  if (unavailable) {
    parsed.warnings.push(`EBOOK_IMAGE_UNAVAILABLE: ${unavailable} image occurrence${unavailable === 1 ? ' is' : 's are'} unavailable.`);
  }
  if (unavailableStylesheet) parsed.warnings.push(`EBOOK_STYLESHEET_IMAGE_UNAVAILABLE: ${unavailableStylesheet} stylesheet image reference(s) are unavailable; see ebook image evidence.`);
  if (mediaCount) parsed.warnings.push(`EBOOK_MEDIA_STATIC_PLACEHOLDER: ${mediaCount} audio/video occurrence(s) have no verified local original.`);
  if (mediaCount || parsed.document.media?.length) parsed.coverage.media = {
    availableOriginals: parsed.document.media?.length ?? 0, unavailableOccurrences: mediaCount,
    referencedOccurrences: parsed.document.pictures.filter(p => p.mediaRoute).length,
  };
  parsed.coverage.imageAssets = { occurrences: images.assets.length, available: availableKeys.size, issues: images.issues.length };
  const imageIssues = images.issues.filter(issue => !/^(?:font|media):/.test(issue.key)
    && availableKeys.has(Number(issue.key)) && parsed.document.pictures[Number(issue.key)]?.usage !== 'stylesheet');
  if (imageIssues.length) parsed.warnings.push(`EBOOK_IMAGE_EXTRACTION: ${imageIssues.length} image extraction issue${imageIssues.length === 1 ? '' : 's'} with available previews.`);
  for (const issue of images.issues.filter(issue => issue.key.startsWith('font:'))) parsed.warnings.push(`EBOOK_FONT_RESOURCE: ${issue.source}: ${issue.code}: ${issue.message}`);
  for (const issue of images.issues.filter(issue => issue.key.startsWith('media:'))) parsed.warnings.push(`EBOOK_MEDIA_RESOURCE: ${issue.source}: ${issue.code}: ${issue.message}`);
  const omitted = parsed.document.sections.filter(section => section.issueCodes?.includes(EBOOK_OMITTED_CONTENT));
  if (omitted.length && omitted.every(ebookScriptOnly)) {
    parsed.warnings = parsed.warnings.map(warning => warning.startsWith(`${EBOOK_OMITTED_CONTENT}:`)
      ? `${EBOOK_OMITTED_CONTENT}: Script elements omitted in ${omitted.length} ${omitted.length === 1 ? 'section' : 'sections'}.`
      : warning);
  }
  parsed.coverage.semanticQuality = parsed.warnings.some(warning => ebookWarningHasKnownLoss(warning, parsed.document.sections)) ? 'known-loss' : 'not-verified';
  const storedAssets = images.files.reduce((sum, file) => sum + (deferSourceImages && file.sourceRange ? 0 : file.bytes), 0);
  let remainingArtifactBytes = config.maxArtifactBytes - storedAssets - packing.views.size - packing.sourceBytes;
  if (remainingArtifactBytes < 0) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Electronic book artifact set exceeds its byte budget.');
  await writeFile(join(outputDir, EBOOK_SOURCES), packing.sources, { mode: 0o600, flag: 'wx' });
  await writeFile(join(outputDir, 'view.txt'), packing.views, { mode: 0o600, flag: 'wx' });
  remainingArtifactBytes -= await writeJsonStreamed(
    join(outputDir, 'ebook-images.json'),
    images as unknown as Record<string, unknown>,
    remainingArtifactBytes,
    new Set(['assets', 'files', 'issues', 'resources', 'packageEntries']),
  );
  remainingArtifactBytes -= await writeJsonStreamed(
    join(outputDir, 'line-index.json'),
    packing.index(parsed.index),
    remainingArtifactBytes,
    new Set(['blocks', 'sources', 'stylePool', 'picturePositions']),
  );
  await writeJsonStreamed(
    join(outputDir, 'ebook.json'),
    packing.document(parsed.document),
    remainingArtifactBytes,
    new Set(['sections', 'texts', 'tables', 'pictures', 'navigation']),
  );
  parentPort!.postMessage({ ok: true, usedBytes: readerMemoryBytes(), result: { artifacts: { document: 'ebook.json', sources: EBOOK_SOURCES, view: 'view.txt', index: 'line-index.json', images: 'ebook-images.json' }, format, parserFingerprint: fingerprint,
    totalLines: parsed.index.totalLines, pageCount: null, locationKind: 'ebook-section', processing: 'complete',
    sectionCount: parsed.document.sections.length, sourceSha256: parsed.document.metadata.sourceSha256, coverage: parsed.coverage, warnings: parsed.warnings } });
}
function execute(config: DocumentConfig, operation: EbookWorkerOperation, work: () => Promise<void>) {
  return withRecoveryMode(config.recoveryMode ?? 'strict', () => withSharpOperation(work))
    .catch(error => parentPort!.postMessage({ ok: false, error: failurePayload(error, operation) }));
}

if (imageInput?.operation === 'image') {
  void execute(imageInput.config, 'image', () => render(imageInput)).finally(() => parentPort!.close());
} else {
  parentPort!.on('message', (request: EbookRequest) => { void execute(request.config, 'parse', () => parse(request)); });
}
