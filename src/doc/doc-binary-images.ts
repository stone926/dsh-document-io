import { framedOfficeArtWmf } from '../office/office-metafile-blip.js';
import { addressedDigestName } from '../addressed-files.js';
import type { BinaryAssets } from './doc-binary-assets.js';
import { DEFAULT_CONFIG } from '../config.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { artBuffer, artRecord, binaryCrop, BinaryPictures, drawingProperties, type ArtProperties } from '../office/binary-art.js';
import { planWordImage, wordImageArtifact } from '../word/word-images.js';
import { wmfEquationReading, wmfMathType } from '../office/office-wmf-reading.js';
import type { BinaryBody } from './doc-binary-body.js';
import type { WordObject } from '../word/word-types.js';
import type { DocBinaryConfig, OriginalDocSource } from './doc-binary-source.js';
import type { DocFormatRun } from './doc-binary-formatting.js';

export interface SourceBlip {
  key: string;
  props: ArtProperties;
  locator: Record<string, unknown>;
}

interface EmptyFrame { key: null; locator: Record<string, unknown> }
export class BinaryImages {
  readonly store;
  readonly document;
  private readonly data;
  private readonly maxBytes;
  private readonly limits;
  private readonly cache = new Map<number, SourceBlip | EmptyFrame | null>();

  constructor(source: OriginalDocSource, private readonly body: BinaryBody, readonly assets: BinaryAssets,
    config: DocBinaryConfig) {
    this.store = new BinaryPictures(config.maxUncompressedBytes ?? DEFAULT_CONFIG.maxUncompressedBytes);
    this.document = artBuffer(source.document);
    this.data = source.file.stream('Data');
    this.maxBytes = config.maxWordPictureBytes ?? config.maxImageBytes ?? DEFAULT_CONFIG.maxImageBytes;
    this.limits = { maxImagePixels: config.maxWordPicturePixels ?? config.maxImagePixels ?? DEFAULT_CONFIG.maxImagePixels,
      maxImageDimension: config.maxImageDimension };
  }

  // MS-DOC PICFAndOfficeArtData. Inline OfficeArt binds BLIPs in property
  // order. The numeric pib operand is not an index into the shared BStore.
  inline(run: DocFormatRun) {
    const flags = new Map(run.properties.map(p => [Number(p.opcode), p.value]));
    const offset = flags.get(0x6a03);
    if (flags.get(0x0855) !== 1 || flags.get(0x0806) || flags.get(0x080a) || offset === undefined) return;
    const cached = this.cache.get(offset);
    if (cached !== undefined) return cached ?? undefined;
    this.cache.set(offset, null);
    const data = this.data;
    if (!data || offset + 68 > data.size) return;
    const picf = data.read(offset, 68);
    const length = picf.readUInt32LE(), end = offset + length, type = picf.readUInt16LE(6);
    if (picf.readUInt16LE(4) !== 68 || length < 76 || length > this.maxBytes || end > data.size
        || type !== 100 && type !== 102) return;
    const at = offset + 68, nameBytes = type === 102 ? 1 + data.read(at, 1)[0]! : 0;
    const shape = artRecord(data, at + nameBytes, end);
    if (shape?.kind !== 0xf004 || (shape.flags & 15) !== 15) return;
    const fields = drawingProperties(data, shape);
    if (!fields) return;
    if (shape.end === end && fields.type === 75 && !fields.props.values.has(0x104) && !fields.props.values.has(0x186)) {
      const frame: EmptyFrame = { key: null, locator: { kind: 'empty-picture-frame', stream: 'Data', offset, length,
        shape: fields.id, chpx: run.offset } };
      this.cache.set(offset, frame);
      return frame;
    }
    const image = artRecord(data, shape.end, end);
    if (!image || image.end !== end || !fields.props.values.has(0x104) || fields.props.values.has(0x186)) return;
    const key = this.store.register(data, image);
    if (!key) return;
    const item = { key, props: fields.props, locator: { kind: 'inline', stream: 'Data', offset, length,
      shape: fields.id, chpx: run.offset, fbse: shape.end } };
    this.cache.set(offset, item);
    return item;
  }

  equationPreview(blip: SourceBlip) {
    if (binaryCrop(blip.props) !== undefined || !this.store.wmfFrame(blip.key)) return;
    if ((this.store.size(blip.key) ?? Infinity) > this.maxBytes) return;
    const data = this.store.equationMetafile(blip.key);
    if (!data) return;
    const reading = wmfEquationReading(data);
    if (reading) return { ...reading, data };
  }

  async save(object: WordObject, blip: SourceBlip) {
    const { key, props, locator } = blip;
    object.locator.picture = locator;
    const crop = binaryCrop(props);
    if (crop === null) return 'invalid-crop';
    let data = this.store.readSync(key, this.maxBytes);
    const original = data;
    let plan = await planWordImage(data, this.limits, true);
    if (plan.status === 'unavailable' && plan.details.failureReason === 'standard-wmf-frame-or-records-unverified') {
      const alternate = framedOfficeArtWmf(data, this.store.wmfFrame(key));
      if (alternate && alternate.data.length <= this.maxBytes) {
        locator.originalBlip = { bytes: data.length, sha256: plan.details.sourceSha256, ...alternate.details };
        data = alternate.data;
        plan = await planWordImage(data, this.limits, true);
      }
    }
    if (plan.status === 'too-large') return 'image-budget';
    if (plan.status !== 'ready') return String(plan.details.failureReason ?? 'unavailable');
    const digest = String(plan.provenance.sourceSha256);
    const artifact = wordImageArtifact(plan, { part: addressedDigestName(digest, 'bin') }, this.limits, { crop });
    if (!artifact) return 'invalid-crop';
    if (!this.assets.save(data, digest)) return 'image-budget';
    const id = object.sourceId + ':blip';
    this.body.graph.representations.push({ id, sourceId: object.sourceId, ownerId: object.sourceId,
      kind: 'static-image', role: 'preview', origin: 'original-binary', status: 'ready', execution: 'ready',
      admission: 'accepted', sourceCoverage: 'accounted', correctness: 'not-independently-verified', artifact,
      provenance: { ...plan.provenance, ...locator, activation: 'none' } });
    object.representationIds.push(id);
    Object.assign(object.attributes, { image: artifact, disposition: 'represented', description: props.strings.get(0x381), shapeName: props.strings.get(0x380) });
    if (!crop && !object.attributes.originalField && !object.attributes.embeddedDocument && this.store.wmfFrame(key)
        && original.length >= 18 && original.length <= 65536) {
      const wmf = original.subarray(0, original.readUInt32LE(6) * 2);
      const math = wmfMathType(wmf);
      const preview = !math && wmfEquationReading(wmf);
      if (math || preview && preview.text) {
        object.attributes.pictureText = true;
        if (math) this.body.reading(object, 'latex', math.text, false, { ...math.provenance,
          backend: 'wmf-mtef', offset: math.offset, bytes: math.length, image: id });
        else if (preview) this.body.reading(object, 'text', preview.text, false, {
          backend: 'wmf-positioned-text', runs: preview.runs, image: id });
      }
    }
  }
}

export function imageFailure(error: unknown) {
  const failure = memoryFailure(error);
  if (failure) throw failure;
  if (!(error instanceof DocumentError) || !['DOCUMENT_CORRUPT', 'DOCUMENT_TOO_LARGE', 'DOCUMENT_UNSUPPORTED_IMAGE',
    'DOCUMENT_BACKEND_UNAVAILABLE'].includes(error.code)) throw error;
  return error.code;
}
