import { framedOfficeArtWmf } from '../office/office-metafile-blip.js';
import { emfParagraphs, type EmfReading } from '../office/office-emf-reading.js';
import { drawingLabels, labelSource } from '../office/office-preview-labels.js';
import { MAX_EMF_READING } from '../office/office-emf-records.js';
import type { BinaryPictures } from '../office/binary-art.js';
import { createHash } from 'node:crypto';
import { open, writeFile, type FileHandle } from 'node:fs/promises';
import { join } from 'node:path';
import { DEFAULT_CONFIG } from '../config.js';
import { DocumentError, MEMORY_EXHAUSTED, aborted, isSourceFailure, memoryFailure } from '../errors.js';
import { imageExtension } from '../image/image-delivery.js';
import { applyOfficeImageCrop, planOfficeImageCrop, type OfficeImageCrop } from '../office/office-image-crop.js';
import type { MetafileFontReport } from '../office/office-gdi-fonts.js';
import { WindowsMetafileRenderer } from '../office/office-metafile.js';
import { orientedStaticImageDimensions, planStaticImage, rasterImageProvenance, type StaticImageLimits, type StaticImageReady } from '../office/office-static-image.js';
import { encodeStaticPng, staticImageInput } from '../office/office-static-png.js';
import { inspectOriginalImage, type OriginalImageInfo } from '../image/original-image.js';
import { EMBEDDED_IMAGE_RENDERER_UNAVAILABLE, PICTURE_ASSET_HEADER_BYTES, PICTURE_ASSETS, PICTURE_MANIFEST, isStaticPng } from '../image/picture-resources.js';
import { indexedPngTop } from '../image/png-top.js';
import { pngAlphaRows, pngChunk } from '../image/png-image.js';
import { inkImage } from './pptx-ink-image.js';
import type { InkPlacement } from './pptx-layout-types.js';
import type { PptxPicture } from './pptx-types.js';
import { A, P, R, child, get, qattr, relativeRectangle } from './pptx-xml.js';
import type { DocumentConfig } from '../service-types.js';
import { SHARP_UNAVAILABLE } from '../image/sharp-runtime.js';
import type { XmlNode } from '../word/word-xml.js';
import { relationshipKind, type XlsxRelationship } from '../xlsx/xlsx-opc.js';
import type { XlsxZip } from '../xlsx/xlsx-zip.js';

const COMPATIBILITY_BYTES = 16 * 1024 ** 2;
const METAFILE_CACHE_BYTES = 4 * 1024 ** 2;
const ASSET_BUFFER_BYTES = 256 * 1024;
const PARAGRAPH_PREVIEW_BYTES = 1024 ** 2;
const PARAGRAPH_PREVIEW_PIXELS = 2_000_000;
const TOTAL_BUDGET = 'embedded-image-total-byte-budget';
const INVALID = 'embedded-image-invalid';
const UNAVAILABLE = 'embedded-image-unavailable';

const MAX_SHRINK_STEPS = 12;
const MIN_SHRUNK_EDGE = 64;
type PptxCrop = OfficeImageCrop;
interface PngLimits extends StaticImageLimits { maxImageBytes: number }

async function pptxPicturePng(bytes: Buffer, plan: StaticImageReady, crop: PptxCrop | undefined, fillRect: PptxCrop | undefined,
  limits: PngLimits, renderer: WindowsMetafileRenderer, signal?: AbortSignal): Promise<{ png: Buffer; width: number; height: number; fontReport?: MetafileFontReport } | { reason: string }> {
  const { width, height } = orientedStaticImageDimensions(plan);
  const geometry = planOfficeImageCrop(width, height, crop, limits, fillRect);
  if (!geometry) return { reason: 'embedded-image-crop-invalid' };
  const input = await staticImageInput(bytes, plan, limits.maxImagePixels, true, signal, renderer);
  const report = input.fontReport && (input.fontReport.fonts.length > 0 || input.fontReport.warnings.length > 0) ? input.fontReport : undefined;
  if (!crop && !fillRect && input.nativePng && isStaticPng(input.nativePng, limits)) return { png: input.nativePng, width, height, ...(report && { fontReport: report }) };
  let { width: w, height: h } = geometry;
  for (let attempt = 0; attempt < MAX_SHRINK_STEPS; attempt++) {
    aborted(signal);
    const source = applyOfficeImageCrop(input.open(), geometry, w, h);
    try { return { png: await encodeStaticPng(source, w, h, limits.maxImageBytes, signal), width: w, height: h, ...(report && { fontReport: report }) }; }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE' || error.reason === MEMORY_EXHAUSTED) throw error;
      if (Math.min(w, h) <= MIN_SHRUNK_EDGE) break;
      w = Math.max(1, Math.floor(w * 0.8));
      h = Math.max(1, Math.floor(h * 0.8));
    }
  }
  return { reason: 'embedded-image-byte-budget' };
}

interface PictureGeometry { crop?: PptxCrop; fillRect?: PptxCrop }
interface Source extends PictureGeometry { owner: string; object: string; page?: number; relationship?: string; part?: string }
interface Appearance { layer?: InkPlacement[]; optional?: true; pictureIndex: number; source: Source; reason?: string }
interface Dimensions { mimeType: OriginalImageInfo['mediaType']; width: number; height: number }
interface Output extends Dimensions { artifact: string }
type Picture = { output: Dimensions; bytes: Buffer; evidence: Record<string, unknown> };
type Result = { output: Output; evidence: Record<string, unknown> } | { reason: string; evidence?: Record<string, unknown> };
type Relations = ReadonlyMap<string, XlsxRelationship>;

function readError(error: unknown, signal?: AbortSignal): string {
  aborted(signal);
  const exhausted = memoryFailure(error);
  if (exhausted) throw exhausted;
  if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error;
  if (error.reason === SHARP_UNAVAILABLE) return EMBEDDED_IMAGE_RENDERER_UNAVAILABLE;
  if (error.code === 'DOCUMENT_TOO_LARGE') return 'embedded-image-byte-budget';
  if (error.code === 'DOCUMENT_RENDER_FAILED' || isSourceFailure(error.code, error.reason)) return INVALID;
  throw error;
}

const digest = (data: Buffer) => createHash('sha256').update(data).digest('hex');
const compact = (pictureIndex: number, reason: string) => JSON.stringify({ pictureIndex, reason });

function originalWithinBudget(data: Buffer, limits: Parameters<typeof inspectOriginalImage>[1]) {
  try { return inspectOriginalImage(data, limits); }
  catch (error) {
    if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE') throw error;
  }
}

function originalPicture(data: Buffer, hash: string, image: OriginalImageInfo): Picture {
  const { mediaType, width, height, sourceWidth, sourceHeight, frames, orientation, defaultIsFirstFrame } = image;
  const sourceFormat = mediaType.slice('image/'.length).toUpperCase();
  return { output: { mimeType: mediaType, width, height }, bytes: data, evidence: {
    ...rasterImageProvenance(data, sourceFormat, mediaType, sourceWidth, sourceHeight, hash, 'validated-container'),
    imageKind: 'source', ...(orientation && { exifOrientation: orientation }),
    ...((frames > 1 || defaultIsFirstFrame !== undefined) && { frameCount: frames }),
  } };
}

class PicturePayload {
  private file?: FileHandle;
  private chunks: Buffer[] = [];
  private bytes = 0;
  private position = 0;
  private readonly stored = new WeakMap<Output, { start: number; size: number }>();

  constructor(private readonly path: string, private readonly readable: boolean) {}

  add(bytes: Buffer, output: Output): Promise<void> | undefined {
    const header = Buffer.allocUnsafe(PICTURE_ASSET_HEADER_BYTES);
    header.writeUInt32LE(bytes.length);
    if (this.readable) {
      this.stored.set(output, { start: this.position + header.length, size: bytes.length });
      this.position += header.length + bytes.length;
    }
    this.chunks.push(header, bytes);
    this.bytes += header.length + bytes.length;
    if (this.bytes >= ASSET_BUFFER_BYTES) return this.flush();
  }

  async flush(): Promise<void> {
    if (!this.chunks.length) return;
    const bytes = Buffer.concat(this.chunks, this.bytes);
    this.chunks = [];
    this.bytes = 0;
    this.file ??= await open(this.path, this.readable ? 'wx+' : 'wx', 0o600);
    await this.file.writeFile(bytes);
  }

  async load(output?: Output) {
    const range = output && this.stored.get(output);
    if (!range || !output) return;
    await this.flush();
    const bytes = Buffer.allocUnsafe(range.size);
    const read = await this.file!.read(bytes, 0, range.size, range.start);
    if (read.bytesRead === range.size) return { ...output, bytes };
  }

  async close(): Promise<void> { await this.file?.close(); }
}

export class PptxPictures {
  private readonly drawingReadings = new Map<string, ReturnType<typeof drawingLabels>>();
  private readonly metafileReadings = new Map<string, EmfReading | undefined>();
  private readonly textSources = new WeakMap<PptxPicture, { part: string; crop?: OfficeImageCrop }>();
  private readonly entries: Appearance[] = [];
  private readonly layerInputs = new Set<number>();
  private readonly compatibility = new Map<string, Promise<boolean>>();
  private readonly opacity = new Map<string, boolean>();
  private opacityBytes = 0;
  private readonly renderer: WindowsMetafileRenderer;
  private readonly metafileRenderer = true;
  private readonly sourceLimit: number;
  private readonly compatibilityBytes: number;
  private readonly compatibilityLimits: { maxImagePixels: number; maxImageDimension: number };
  private readonly maxPictures: number;
  private readonly limits;

  constructor(private readonly archive: Pick<XlsxZip, 'size' | 'readSync' | 'physicalName'> & Partial<Pick<BinaryPictures, 'wmfFrame'>>, config: DocumentConfig, private readonly signal?: AbortSignal) {
    this.renderer = new WindowsMetafileRenderer(signal, METAFILE_CACHE_BYTES);
    const maxImageDimension = 65535;
    this.limits = { maxImageBytes: config.maxImageBytes, maxImagePixels: config.maxImagePixels, maxImageDimension };
    this.sourceLimit = Math.min(config.maxInputBytes ?? DEFAULT_CONFIG.maxInputBytes, Math.max(config.maxImageBytes, config.maxImageBytes * 4));
    this.compatibilityBytes = Math.max(COMPATIBILITY_BYTES, config.maxImageBytes);
    this.compatibilityLimits = {
      maxImagePixels: Math.max(40_000_000, config.maxImagePixels),
      maxImageDimension: Math.max(8192, maxImageDimension),
    };
    this.maxPictures = config.maxArchiveEntries ?? DEFAULT_CONFIG.maxArchiveEntries;
  }

  dispose() { this.renderer.dispose(); }

  private part(relation: XlsxRelationship | undefined): string | undefined {
    if (relation?.part && !relation.external && relationshipKind(relation) === 'image') return this.archive.physicalName(relation.part);
  }

  available(relationshipId: string, relations: Relations): Promise<boolean> {
    const part = this.part(relations.get(relationshipId));
    if (!part) return Promise.resolve(false);
    let verified = this.compatibility.get(part);
    if (!verified) {
      verified = this.verify(part);
      this.compatibility.set(part, verified);
    }
    return verified;
  }

  opaque(element: XmlNode, relations: Relations): boolean {
    const fill = child(element, P, 'blipFill');
    const blip = child(fill, A, 'blip');
    const stretch = child(fill, A, 'stretch');
    const id = qattr(blip, R, 'embed');
    if (!id || blip?.children.length || !stretch || child(fill, A, 'tile') || child(fill, A, 'srcRect')
      || ['l', 't', 'r', 'b'].some(key => !['0', '0%', undefined].includes(get(child(stretch, A, 'fillRect'), key)))) return false;
    const part = this.part(relations.get(id));
    if (!part) return false;
    const existing = this.opacity.get(part);
    if (existing !== undefined) return existing;
    const size = this.archive.size(part);
    if (!size || size > this.sourceLimit || this.opacityBytes + size > this.compatibilityBytes) return false;
    this.opacityBytes += size;
    let opaque = false;
    try {
      const data = this.archive.readSync(part, this.sourceLimit);
      const image = originalWithinBudget(data, this.limits);
      if (image?.mediaType === 'image/jpeg') opaque = true;
      else if (image?.mediaType === 'image/png' && image.frames === 1 && image.defaultIsFirstFrame === undefined && data[25]! < 4) {
        opaque = true;
        for (let at = 8; at < data.length;) {
          const chunk = pngChunk(data, at)!;
          if (chunk.type === 'tRNS') { opaque = false; break; }
          at = chunk.next;
        }
      }
    } catch (error) { readError(error, this.signal); }
    this.opacity.set(part, opaque);
    return opaque;
  }

  tableAspectMatches(relationshipId: string, relations: Relations, ratio: number) {
    const part = this.part(relations.get(relationshipId));
    const size = part && this.archive.size(part);
    if (!part || !size || size > Math.min(PARAGRAPH_PREVIEW_BYTES, this.sourceLimit)) return false;
    try {
      const bytes = this.archive.readSync(part, size);
      const image = originalWithinBudget(bytes, this.limits);
      return !!image && image.mediaType === 'image/png' && image.frames === 1 && image.width >= 96 && image.height >= 32
        && Math.abs(image.width / image.height / ratio - 1) <= 0.04;
    } catch (error) { readError(error, this.signal); return false; }
  }

  private topCrop(bytes: Buffer, crop: OfficeImageCrop) {
    if (crop[0] || crop[1] || crop[2] || crop[3] <= 0 || bytes.length < 33 || bytes[25] !== 3) return;
    const width = bytes.readUInt32BE(16), height = bytes.readUInt32BE(20);
    if (!width || !height) return;
    const area = planOfficeImageCrop(width, height, crop, this.limits);
    if (!area || area.height !== area.cropHeight || area.width !== width) return;
    return indexedPngTop(bytes, area.cropHeight, this.limits);
  }

  croppedRows(relationshipId: string, relations: Relations, crop: OfficeImageCrop) {
    const part = this.part(relations.get(relationshipId));
    const size = part && this.archive.size(part);
    if (!part || !size || size > Math.min(this.sourceLimit, PARAGRAPH_PREVIEW_BYTES)) return;
    let data: Buffer;
    try { data = this.archive.readSync(part, size); }
    catch (error) { readError(error, this.signal); return; }
    return this.topCrop(data, crop)?.ink;
  }

  paragraphRows(relationshipId: string, relations: Relations) {
    const part = this.part(relations.get(relationshipId));
    if (!part) return;
    const size = this.archive.size(part);
    if (!size || size > PARAGRAPH_PREVIEW_BYTES) return;
    let data: Buffer;
    try { data = this.archive.readSync(part, PARAGRAPH_PREVIEW_BYTES); }
    catch (error) { readError(error, this.signal); return; }
    const raster = pngAlphaRows(data, PARAGRAPH_PREVIEW_PIXELS);
    if (raster) return { ...raster, part, sha256: digest(data) };
  }

  private async verify(part: string): Promise<boolean> {
    const size = this.archive.size(part);
    if (!size || size > this.compatibilityBytes) return false;
    try {
      const data = this.archive.readSync(part, this.compatibilityBytes);
      if (inspectOriginalImage(data, this.compatibilityLimits)) return true;
      const plan = await planStaticImage(data, this.compatibilityLimits, { metafileRenderer: this.metafileRenderer, signal: this.signal });
      if (plan.status !== 'ready' || plan.width > this.compatibilityLimits.maxImageDimension || plan.height > this.compatibilityLimits.maxImageDimension) return false;
      const input = await staticImageInput(data, plan, this.compatibilityLimits.maxImagePixels, true, this.signal, this.renderer);
      if (!input.nativePng) await input.open().stats();
      aborted(this.signal);
      return true;
    } catch (error) {
      aborted(this.signal);
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      if (error instanceof DocumentError) readError(error, this.signal);
      return false;
    }
  }

  add(node: XmlNode, relations: Relations, owner: string, picture: PptxPicture): void {
    const pictureIndex = this.entries.length;
    if (pictureIndex >= this.maxPictures) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Presentation picture inventory exceeds its object budget.', { stage: 'parse' });
    const fill = child(node, P, 'blipFill'), blip = child(fill, A, 'blip');
    const embed = qattr(blip, R, 'embed'), link = qattr(blip, R, 'link'), relationship = embed ?? link;
    const relation = relationship === undefined ? undefined : relations.get(relationship);
    const part = embed === undefined ? undefined : this.part(relation);
    const crop = relativeRectangle(child(fill, A, 'srcRect'), !!child(fill, A, 'tile'));
    const fillRect = relativeRectangle(child(child(fill, A, 'stretch'), A, 'fillRect'));
    const source = { owner, object: picture.sourceObject, page: picture.prov[0]?.page_no, relationship, part, ...(crop && { crop }), ...(fillRect && { fillRect }) };
    const reason = relation?.external || link && !embed ? 'embedded-image-external' : !part ? UNAVAILABLE
      : crop === null ? 'embedded-image-crop-invalid' : fillRect === null ? 'embedded-image-fill-invalid' : undefined;
    if (picture.plainPlacement && !link && part && !reason && !fillRect && /\.(?:emf|wmf)$/iu.test(part)) {
      this.textSources.set(picture, { part, crop: crop ?? undefined });
    }
    this.entries.push({ pictureIndex, source, reason });
  }

  private metafileBytes(part: string) {
    const size = this.archive.size(part);
    if (!size || size > Math.min(this.sourceLimit, MAX_EMF_READING)) return;
    try { return this.archive.readSync(part, size); }
    catch (error) { readError(error, this.signal); return; }
  }

  drawingLabels(picture: PptxPicture) {
    const source = this.textSources.get(picture);
    if (!picture.previewName || !labelSource(picture.previewName) || !source || source.crop) return;
    const { part } = source;
    if (!this.drawingReadings.has(part)) {
      const data = this.metafileBytes(part);
      this.drawingReadings.set(part, data && drawingLabels(data));
    }
    const labels = this.drawingReadings.get(part);
    if (labels) return { part, ...labels };
  }

  metafileText(picture: PptxPicture, normalized: boolean) {
    const source = this.textSources.get(picture);
    if (!source || !/\.emf$/iu.test(source.part)) return;
    const { part, crop } = source;
    const key = JSON.stringify([part, crop, normalized]);
    if (!this.metafileReadings.has(key)) {
      const data = this.metafileBytes(part);
      if (!data) return;
      this.metafileReadings.set(key, emfParagraphs(data, normalized ? 'normalized' : 'original', crop));
    }
    const result = this.metafileReadings.get(key);
    if (result) return { part, crop, ...result };
  }

  addLayer(owner: string, picture: PptxPicture, layer: InkPlacement[]) {
    const pictureIndex = this.entries.length;
    if (pictureIndex >= this.maxPictures || layer.some(p => !this.entries[p.pictureIndex])) return false;
    for (const p of layer) this.layerInputs.add(p.pictureIndex);
    this.entries.push({ pictureIndex, optional: true, layer, source: { owner, object: picture.sourceObject, page: picture.prov[0]?.page_no } });
    return true;
  }

  addBinary(owner: string, picture: PptxPicture, part?: string, crop?: OfficeImageCrop): void {
    const pictureIndex = this.entries.length;
    if (pictureIndex >= this.maxPictures) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Presentation picture inventory exceeds its object budget.', { stage: 'parse' });
    this.entries.push({ pictureIndex, source: { owner, object: picture.sourceObject, page: picture.prov[0]?.page_no, part, crop },
      ...(part ? {} : { reason: UNAVAILABLE }) });
  }

  addRelationship(relationship: string, relations: Relations, owner: string, picture: PptxPicture, geometry?: PictureGeometry, optional = false): void {
    const pictureIndex = this.entries.length;
    if (pictureIndex >= this.maxPictures) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Presentation picture inventory exceeds its object budget.', { stage: 'parse' });
    const relation = relations.get(relationship);
    const part = this.part(relation);
    const source = { owner, object: picture.sourceObject, page: picture.prov[0]?.page_no, relationship, part, ...geometry };
    const reason = relation?.external ? 'embedded-image-external' : !part ? UNAVAILABLE : undefined;
    this.entries.push({ pictureIndex, source, reason, ...(optional && { optional: true }) });
  }

  private async prepare(data: Buffer, hash: string, { crop, fillRect, part }: Source): Promise<Picture | Extract<Result, { reason: string }>> {
    const clipped = crop && !fillRect && this.topCrop(data, crop);
    if (clipped) {
      const { width, height, png, originalHeight } = clipped;
      return { bytes: png, output: { mimeType: 'image/png', width, height }, evidence: {
        ...rasterImageProvenance(data, 'PNG', 'image/png', width, originalHeight, hash, 'validated-container'),
        imageKind: 'static-png', backend: 'indexed-png-rows',
      } };
    }
    const original = crop || fillRect ? undefined : originalWithinBudget(data, this.limits);
    if (original) return originalPicture(data, hash, original);
    const options = { metafileRenderer: this.metafileRenderer, allowResizeRaster: true, signal: this.signal };
    let plan = await planStaticImage(data, this.limits, { ...options, sourceSha256: hash });
    let recovered: Record<string, unknown> | undefined;
    if (part && plan.status === 'unavailable' && plan.details.failureReason === 'standard-wmf-frame-or-records-unverified') {
      const alternate = framedOfficeArtWmf(data, this.archive.wmfFrame?.(part));
      if (alternate && alternate.data.length <= this.sourceLimit) {
        const replacement = await planStaticImage(alternate.data, this.limits, options);
        if (replacement.status === 'ready') {
          recovered = { sourceFormat: 'WMF', sourceMediaType: 'image/wmf', sourceSha256: hash, sourceBytes: data.length,
            renderInput: { ...alternate.details, sha256: replacement.provenance.sourceSha256, bytes: alternate.data.length } };
          data = alternate.data;
          plan = replacement;
        }
      }
    }
    if (plan.status !== 'ready') {
      if (plan.status === 'too-large') return { reason: 'embedded-image-pixel-budget', evidence: { sourceBytes: data.length, sourceSha256: hash } };
      const reason = plan.details.failureReason === SHARP_UNAVAILABLE ? EMBEDDED_IMAGE_RENDERER_UNAVAILABLE :
        plan.details.failureReason === 'metafile-renderer-unavailable' ? 'embedded-image-metafile-renderer-unavailable' :
        plan.details.sourceFormat === null ? 'embedded-image-format-not-supported' : INVALID;
      return { reason, evidence: plan.details };
    }
    const evidence: Record<string, unknown> = { ...plan.provenance, ...recovered, imageKind: 'static-png', backend: plan.backend, ...(plan.orientation && { exifOrientation: plan.orientation }),
      ...(((plan.pages ?? 1) > 1 || plan.standaloneDefaultImage) && { frameCount: plan.pages,
        ...(plan.standaloneDefaultImage ? { renderedImage: 'default' } : { renderedFrame: 1 }) }) };
    let image;
    try { image = await pptxPicturePng(data, plan, crop, fillRect, this.limits, this.renderer, this.signal); }
    catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      return { reason: error instanceof DocumentError ? readError(error, this.signal) : INVALID, evidence };
    }
    if ('reason' in image) return { reason: image.reason, evidence };
    const { png, width, height, fontReport } = image;
    if (fontReport) evidence.fontReport = fontReport;
    return { bytes: png, output: { mimeType: 'image/png', width, height }, evidence };
  }

  async write(outputDir: string, maxBytes: number): Promise<string | undefined> {
    if (!this.entries.length) return;
    const payload = new PicturePayload(join(outputDir, PICTURE_ASSETS), !!this.layerInputs.size);
    try {
      await this.writeInventory(outputDir, maxBytes, payload);
      return PICTURE_MANIFEST;
    } finally { await payload.close(); }
  }

  private async writeInventory(outputDir: string, maxBytes: number, payload: PicturePayload): Promise<void> {
    const encoded = this.entries.map(({ pictureIndex }) => compact(pictureIndex, TOTAL_BUDGET));
    let manifestSize = encoded.reduce((size, entry) => size + Buffer.byteLength(entry), encoded.length + 1);
    let assetBytes = 0;
    const maxManifest = maxBytes;
    if (manifestSize > maxManifest) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Picture inventory exceeds its remaining artifact byte budget.', { stage: 'parse' });
    const results = new Map<string, Result>(), hashes = new Map<string, string>(), outputs = new Map<string, Output>();
    const store = (index: number, entry: object, bytes = 0) => {
      const value = JSON.stringify(entry), extra = Buffer.byteLength(value) - Buffer.byteLength(encoded[index]!);
      if (manifestSize + extra > maxManifest || manifestSize + extra + assetBytes + bytes > maxBytes) return false;
      encoded[index] = value;
      manifestSize += extra;
      return true;
    };
    const inputs = new Map<number, Output>();
    // Table previews and ink layers use the remaining bytes after the
    // primary slide content. The manifest and the length-prefixed payload
    // share that order. pictureIndex remains the original source position.
    const ordered = this.entries.some(e => e.optional)
      ? [...this.entries.filter(e => !e.optional), ...this.entries.filter(e => e.optional)] : this.entries;
    for (const entry of ordered) {
      aborted(this.signal);
      const { pictureIndex, source } = entry, part = source.part;
      const savedEvidence = (evidence?: Record<string, unknown>) => ({ ...source, ...evidence });
      const failed = ({ reason, evidence }: Extract<Result, { reason: string }>) => {
        if (!store(pictureIndex, { pictureIndex, reason, sourceImage: savedEvidence(evidence) })) store(pictureIndex, { pictureIndex, reason });
      };
      const remember = (output: Output, evidence: Record<string, unknown>) => {
        if (this.layerInputs.has(pictureIndex) && evidence.frameCount === undefined) inputs.set(pictureIndex, output);
      };
      const saved = (result: Result) => {
        if ('reason' in result) failed(result);
        else if (store(pictureIndex, { pictureIndex, evidenceKind: 'embedded-asset', ...result.output, sourceImage: savedEvidence(result.evidence) })) {
          remember(result.output, result.evidence);
        }
      };
      let picture: Awaited<ReturnType<PptxPictures['prepare']>>, result: Result | undefined;
      let cacheKey: string, data: Buffer | undefined, hash: string | undefined;
      if (entry.layer) {
        const merged = await inkImage(entry.layer, id => payload.load(inputs.get(id)), this.limits, this.signal);
        if (!merged) { failed({ reason: UNAVAILABLE }); continue; }
        picture = merged;
        cacheKey = 'ink-' + pictureIndex;
      } else {
        if (entry.reason || !part) { failed({ reason: entry.reason ?? UNAVAILABLE }); continue; }
        const frame = this.archive.wmfFrame?.(part);
        const key = (hash: string) => `${hash}:${source.crop?.join(',') ?? ''}:${source.fillRect?.join(',') ?? ''}${frame ? ':' + JSON.stringify(frame) : ''}`;
        const known = hashes.get(part);
        result = known ? results.get(key(known)) : undefined;
        if (result) { saved(result); continue; }
        const size = this.archive.size(part);
        if (!size || size > this.sourceLimit) { failed({ reason: size ? 'embedded-image-byte-budget' : INVALID, evidence: { sourceBytes: size } }); continue; }
        try { data = this.archive.readSync(part, this.sourceLimit); }
        catch (error) { failed({ reason: readError(error, this.signal), evidence: { sourceBytes: size } }); continue; }
        hash = known ?? digest(data);
        hashes.set(part, hash);
        cacheKey = key(hash);
        result = results.get(cacheKey);
        if (result) { saved(result); continue; }
        picture = await this.prepare(data, hash, source);
      }
      if ('reason' in picture) result = picture;
      else {
        const { bytes, evidence } = picture;
        const imageHash = bytes === data && hash ? hash : digest(bytes);
        const previous = outputs.get(imageHash);
        const extension = imageExtension(picture.output.mimeType);
        const output = previous ?? { artifact: `picture-${String(pictureIndex).padStart(5, '0')}.${extension}`, ...picture.output };
        evidence.imageSha256 = imageHash;
        const additional = previous ? 0 : bytes.length;
        if (store(pictureIndex, { pictureIndex, evidenceKind: 'embedded-asset', ...output, sourceImage: savedEvidence(evidence) }, additional)) {
          if (!previous) {
            const written = payload.add(bytes, output);
            if (written) await written;
            outputs.set(imageHash, output);
            assetBytes += additional;
          }
          remember(output, evidence);
          results.set(cacheKey, { output, evidence });
          continue;
        }
        result = { reason: TOTAL_BUDGET, evidence };
      }
      results.set(cacheKey, result);
      failed(result);
    }
    aborted(this.signal);
    await payload.flush();
    await writeFile(join(outputDir, PICTURE_MANIFEST), `[${ordered.map(item => encoded[item.pictureIndex]).join(',')}]`, { flag: 'wx', mode: 0o600 });
  }
}
