import { createHash } from 'node:crypto';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { DocumentError, aborted, isSourceFailure, memoryFailure } from './errors.js';
import { windowsMetafileBackend } from './office-gdiplus.js';
import { WindowsMetafileRenderer } from './office-metafile.js';
import { planStaticImage } from './office-static-image.js';
import { staticImageInput } from './office-static-png.js';
import { MAX_PICTURES, PICTURE_MANIFEST, PICTURE_MANIFEST_BYTES } from './picture-resources.js';
import type { PptxPicture } from './pptx-types.js';
import { pptxPicturePng, type PptxCrop } from './pptx-picture-pixels.js';
import { A, P, R, child, get, qattr, xmlInteger } from './pptx-xml.js';
import type { DocumentConfig } from './service-types.js';
import { SHARP_UNAVAILABLE } from './sharp-runtime.js';
import type { XmlNode } from './word-xml.js';
import { relationshipKind, type XlsxRelationship } from './xlsx-opc.js';
import type { XlsxZip } from './xlsx-zip.js';

const MAX_SOURCE_BYTES = 32 * 1024 ** 2;
const COMPATIBILITY_BYTES = 16 * 1024 ** 2;
const COMPATIBILITY_LIMITS = { maxImagePixels: 40_000_000, maxImageDimension: 8192 };
const METAFILE_CACHE_BYTES = 4 * 1024 ** 2;
const TOTAL_BUDGET = 'embedded-image-total-byte-budget';
const INVALID = 'embedded-image-invalid';
const UNAVAILABLE = 'embedded-image-unavailable';
const RENDERER_UNAVAILABLE = 'embedded-image-renderer-unavailable';

interface Source {
  owner: string; object: string; page?: number; relationship?: string; part?: string; crop?: PptxCrop;
}
interface Appearance { pictureIndex: number; source: Source; reason?: string }
interface Output { artifact: string; width: number; height: number }
type Result = { output: Output; evidence: Record<string, unknown> } | { reason: string; evidence?: Record<string, unknown> };
type Relations = ReadonlyMap<string, XlsxRelationship>;

function sourceCrop(fill: XmlNode | undefined): PptxCrop | undefined | null {
  const rect = child(fill, A, 'srcRect');
  if (!rect) return;
  const tiled = !!child(fill, A, 'tile');
  const sides = ['l', 't', 'r', 'b'].map(name => {
    const written = get(rect, name)?.trim() ?? '0';
    const value = /^[+-]?(?:\d*\.)?\d+%$/.test(written) ? Number(written.slice(0, -1)) * 1000 : xmlInteger(written);
    return Math.max(tiled ? 0 : -Infinity, value ?? NaN);
  }) as [number, number, number, number];
  if (!sides.every(value => Number.isFinite(value) && value >= -0x80000000 && value <= 0x7fffffff) ||
    sides[0] + sides[2] >= 100_000 || sides[1] + sides[3] >= 100_000) return null;
  return sides.some(Boolean) ? sides : undefined;
}

function readError(error: unknown, signal?: AbortSignal): string {
  aborted(signal);
  const exhausted = memoryFailure(error);
  if (exhausted) throw exhausted;
  if (!(error instanceof DocumentError) || error.code === 'FS_ABORTED') throw error;
  if (error.reason === SHARP_UNAVAILABLE) return RENDERER_UNAVAILABLE;
  if (error.code === 'DOCUMENT_TOO_LARGE') return 'embedded-image-byte-budget';
  if (error.code === 'DOCUMENT_RENDER_FAILED' || isSourceFailure(error.code, error.reason)) return INVALID;
  throw error;
}

const digest = (data: Buffer) => createHash('sha256').update(data).digest('hex');
const compact = (pictureIndex: number, reason: string) => JSON.stringify({ pictureIndex, reason });

export class PptxPictures {
  private readonly entries: Appearance[] = [];
  private readonly compatibility = new Map<string, Promise<boolean>>();
  private readonly renderer: WindowsMetafileRenderer;
  private readonly metafileRenderer = !!windowsMetafileBackend;
  private readonly sourceLimit: number;
  private readonly limits;

  constructor(private readonly archive: XlsxZip, config: DocumentConfig, private readonly signal?: AbortSignal) {
    this.renderer = new WindowsMetafileRenderer(signal, METAFILE_CACHE_BYTES);
    this.limits = { maxImageBytes: config.maxImageBytes, maxImagePixels: config.maxImagePixels, maxImageDimension: config.maxImageDimension ?? 8192 };
    this.sourceLimit = Math.min(MAX_SOURCE_BYTES, config.maxImageBytes * 4);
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

  private async verify(part: string): Promise<boolean> {
    const size = this.archive.size(part);
    if (!size || size > COMPATIBILITY_BYTES) return false;
    try {
      const data = this.archive.readSync(part, COMPATIBILITY_BYTES);
      const plan = await planStaticImage(data, COMPATIBILITY_LIMITS, { metafileRenderer: this.metafileRenderer, signal: this.signal });
      if (plan.status !== 'ready' || plan.width > COMPATIBILITY_LIMITS.maxImageDimension || plan.height > COMPATIBILITY_LIMITS.maxImageDimension) return false;
      const input = await staticImageInput(data, plan, COMPATIBILITY_LIMITS.maxImagePixels, true, this.signal, this.renderer);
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
    if (pictureIndex >= MAX_PICTURES) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Presentation picture inventory exceeds its object budget.', { stage: 'parse' });
    const fill = child(node, P, 'blipFill'), blip = child(fill, A, 'blip');
    const embed = qattr(blip, R, 'embed'), link = qattr(blip, R, 'link'), relationship = embed ?? link;
    const relation = relationship === undefined ? undefined : relations.get(relationship);
    const part = embed === undefined ? undefined : this.part(relation), crop = sourceCrop(fill);
    const source = { owner, object: picture.sourceObject, page: picture.prov[0]?.page_no, relationship, part, ...(crop && { crop }) };
    const reason = relation?.external || link && !embed ? 'embedded-image-external' : !part ? UNAVAILABLE : crop === null ? 'embedded-image-crop-invalid' : undefined;
    this.entries.push({ pictureIndex, source, reason });
  }

  async write(outputDir: string, maxBytes: number): Promise<string | undefined> {
    if (!this.entries.length) return;
    const encoded = this.entries.map(({ pictureIndex }) => compact(pictureIndex, TOTAL_BUDGET));
    let manifestSize = encoded.reduce((size, entry) => size + Buffer.byteLength(entry), encoded.length + 1);
    let pngSize = 0;
    const maxManifest = Math.min(maxBytes, PICTURE_MANIFEST_BYTES);
    if (manifestSize > maxManifest) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Picture inventory exceeds its remaining artifact byte budget.', { stage: 'parse' });
    const results = new Map<string, Result>(), hashes = new Map<string, string>(), pngs = new Map<string, Output>();
    const store = (index: number, entry: object, bytes = 0) => {
      const value = JSON.stringify(entry), extra = Buffer.byteLength(value) - Buffer.byteLength(encoded[index]!);
      if (manifestSize + extra > maxManifest || manifestSize + extra + pngSize + bytes > maxBytes) return false;
      encoded[index] = value;
      manifestSize += extra;
      return true;
    };
    for (const entry of this.entries) {
      aborted(this.signal);
      const { pictureIndex, source } = entry, part = source.part;
      const savedEvidence = (evidence?: Record<string, unknown>) => ({ ...source, ...evidence });
      const failed = ({ reason, evidence }: Extract<Result, { reason: string }>) => {
        if (!store(pictureIndex, { pictureIndex, reason, sourceImage: savedEvidence(evidence) })) store(pictureIndex, { pictureIndex, reason });
      };
      const saved = (result: Result) => {
        if ('reason' in result) failed(result);
        else store(pictureIndex, { pictureIndex, evidenceKind: 'embedded-asset', ...result.output, sourceImage: savedEvidence(result.evidence) });
      };
      if (entry.reason || !part) { failed({ reason: entry.reason ?? UNAVAILABLE }); continue; }
      const key = (hash: string) => `${hash}:${source.crop?.join(',') ?? ''}`;
      const known = hashes.get(part);
      let result = known ? results.get(key(known)) : undefined;
      if (result) { saved(result); continue; }
      if (maxBytes - manifestSize - pngSize < 45) { failed({ reason: TOTAL_BUDGET }); continue; }
      const size = this.archive.size(part);
      if (!size || size > this.sourceLimit) { failed({ reason: size ? 'embedded-image-byte-budget' : INVALID, evidence: { sourceBytes: size } }); continue; }
      let data: Buffer;
      try { data = this.archive.readSync(part, this.sourceLimit); }
      catch (error) { failed({ reason: readError(error, this.signal), evidence: { sourceBytes: size } }); continue; }
      const hash = known ?? digest(data);
      hashes.set(part, hash);
      const cacheKey = key(hash);
      result = results.get(cacheKey);
      if (result) { saved(result); continue; }
      const plan = await planStaticImage(data, this.limits, { metafileRenderer: this.metafileRenderer, allowResizeRaster: true, sourceSha256: hash, signal: this.signal });
      if (plan.status !== 'ready') {
        const reason = plan.status === 'too-large' ? 'embedded-image-pixel-budget' :
          plan.details.failureReason === SHARP_UNAVAILABLE ? RENDERER_UNAVAILABLE :
          plan.details.failureReason === 'metafile-renderer-unavailable' ? 'embedded-image-metafile-renderer-unavailable' :
          plan.details.sourceFormat === null ? 'embedded-image-format-not-supported' : INVALID;
        result = { reason, evidence: plan.status === 'unavailable' ? plan.details : { sourceBytes: size, sourceSha256: hash } };
      } else {
        const evidence: Record<string, unknown> = { ...plan.provenance, backend: plan.backend, ...(plan.orientation && { exifOrientation: plan.orientation }),
          ...(((plan.pages ?? 1) > 1 || plan.standaloneDefaultImage) && { frameCount: plan.pages,
            ...(plan.standaloneDefaultImage ? { renderedImage: 'default' } : { renderedFrame: 1 }) }) };
        let image;
        try { image = await pptxPicturePng(data, plan, source.crop, this.limits, this.renderer, this.signal); }
        catch (error) {
          const exhausted = memoryFailure(error);
          if (exhausted) throw exhausted;
          image = { reason: error instanceof DocumentError ? readError(error, this.signal) : INVALID };
        }
        if ('reason' in image) result = { reason: image.reason, evidence };
        else {
          const pngHash = digest(image.png), previous = pngs.get(pngHash);
          const { width, height } = image;
          const output = previous ?? { artifact: `picture-${String(pictureIndex).padStart(5, '0')}.png`, width, height };
          evidence.pngSha256 = pngHash;
          const additional = previous ? 0 : image.png.length;
          if (store(pictureIndex, { pictureIndex, evidenceKind: 'embedded-asset', ...output, sourceImage: savedEvidence(evidence) }, additional)) {
            if (!previous) {
              await writeFile(join(outputDir, output.artifact), image.png, { flag: 'wx', mode: 0o600 });
              pngs.set(pngHash, output);
              pngSize += additional;
            }
            results.set(cacheKey, { output, evidence });
            continue;
          }
          result = { reason: TOTAL_BUDGET, evidence };
        }
      }
      results.set(cacheKey, result);
      failed(result);
    }
    aborted(this.signal);
    await writeFile(join(outputDir, PICTURE_MANIFEST), `[${encoded.join(',')}]`, { flag: 'wx', mode: 0o600 });
    return PICTURE_MANIFEST;
  }
}
