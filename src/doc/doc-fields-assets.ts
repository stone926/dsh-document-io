import { binaryHyperlink } from '../office/binary-hyperlink.js';
import type { CfbFile, CfbStream } from '../cfb/cfb-file.js';
import { DocFieldError, docEvidenceBytes, fieldError, needDocRange } from './doc-fields-structures.js';
import type { DocFieldConfig, DocFieldEquation, DocFieldPicture } from './doc-fields-types.js';
import { decodeDocPicfPng, docPicfDisplayProperties, DocPictureError } from './doc-picf.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { EquationError, equationHash } from '../word/word-equation-stream.js';
import { decodeEquationNative } from '../word/word-mtef.js';

export function docPictureLimit(config: DocFieldConfig, key: keyof DocFieldConfig, fallback: number): number {
  const value = key in config ? config[key] : fallback;
  if (value === undefined || !Number.isSafeInteger(value) || value <= 0) {
    throw fieldError('PICTURE_CONFIG_INVALID', 'Picture limits must be positive integers.', { budget: key });
  }
  return value;
}

type Cached<T> = { value: T; bytes: number };

function readStream(stream: CfbStream, path: string, picture = false): Buffer {
  try {
    return stream.read(0, stream.size);
  } catch (error) {
    const memory = memoryFailure(error);
    if (memory) throw memory;
    if (!(error instanceof DocumentError || error instanceof RangeError || (error instanceof Error && 'errno' in error))) throw error;
    throw fieldError(picture ? 'PICTURE_DATA_INVALID' : 'STORAGE_INVALID',
      'Referenced source object stream cannot be read safely.', { stream: path, reason: error.name });
  }
}

export class DocFieldAssets {
  private pictureData?: Buffer;
  private readonly pictures = new Map<number, Cached<DocFieldPicture> | DocFieldError>();
  private readonly equations = new Map<string, Cached<DocFieldEquation>>();
  private hyperlinkBytes = 0;
  private pictureBytes = 0;
  private pictureReturnedBytes = 0;
  private equationBytes = 0;
  private equationReturnedBytes = 0;

  constructor(private readonly ole: CfbFile, private readonly config: DocFieldConfig) {}

  // MS-DOC NilPICFAndBinData with HFD (flags, CLSID and a serialized
  // MS-OSHARED hyperlink). Only inspect the referenced portion of Data.
  hyperlink(location: number) {
    const data = this.ole.stream('Data');
    if (!data || location < 0 || location + 6 > data.size) return;
    const header = data.read(location, 6), size = header.readInt32LE();
    if (header.readUInt16LE(4) !== 68 || size < 93 || size > 16 * 1024 || location + size > data.size) return;
    this.hyperlinkBytes += size;
    if (this.hyperlinkBytes > (this.config.maxArtifactBytes ?? 256 * 1024 ** 2)) return;
    const hfd = data.read(location + 68, size - 68);
    if (hfd[0]! & 4 || hfd.toString('hex', 1, 17) !== 'd0c9ea79f9bace118c8200aa004ba90b') return;
    const address = binaryHyperlink(hfd.subarray(17));
    if (address) return { address, source: { stream: 'Data', offset: location, byteLength: size } };
  }

  private readPicture(location: number): Cached<DocFieldPicture> {
    const maxData = docPictureLimit(this.config, 'maxWordPictureDataBytes', this.config.maxInputBytes ?? 256 * 1024 ** 2);
    const maxPictures = docPictureLimit(this.config, 'maxWordFieldPictureTotalBytes', this.config.maxArtifactBytes ?? 256 * 1024 ** 2);
    if (!this.pictureData) {
      const stream = this.ole.stream('Data');
      if (!stream) throw fieldError('PICTURE_DATA_MISSING', 'Cached picture requires a Data stream.');
      if (stream.size > maxData) throw fieldError('BUDGET_EXCEEDED', 'Picture Data stream exceeds its byte budget.', { stream: 'Data', bytes: stream.size });
      this.pictureData = readStream(stream, 'Data', true);
    }
    needDocRange(this.pictureData, location, 4, fieldError, 'Data');
    const size = Math.max(0, this.pictureData.readInt32LE(location));
    if (this.pictureBytes + size > maxPictures) throw fieldError('BUDGET_EXCEEDED', 'Unique cached PICF bytes exceed their total budget.');
    this.pictureBytes += size;
    const { payload, ...decoded } = decodeDocPicfPng(this.pictureData, location, this.config);
    const properties = docPicfDisplayProperties(this.pictureData, decoded.shape);
    const primary = properties.length === 1 && properties[0]!.propertyId === 0x0104;
    const { mediaType, sha256, width, height, crop } = decoded;
    const value: DocFieldPicture = { status: 'ready', mediaType, sha256, width, height, payloadBase64: payload.toString('base64'),
      byteLength: payload.length, ...(crop !== undefined && { crop }), provenance: { stream: 'Data', picLocation: location, identity: 'source-field-cached-picture-structural-binding',
        displayRole: { status: primary ? 'verified' : 'unverified', role: primary ? 'primary-display-pib' : 'unresolved', properties }, ...decoded } };
    return { value, bytes: docEvidenceBytes(value) };
  }

  picture(location: number): DocFieldPicture {
    let cached = this.pictures.get(location);
    if (!cached) {
      try {
        cached = this.readPicture(location);
      } catch (error) {
        const memory = memoryFailure(error);
        if (memory) throw memory;
        if (error instanceof DocPictureError) {
          const code = error.reason === 'unsupported' ? 'PICTURE_UNSUPPORTED' : 'PICTURE_INVALID';
          cached = fieldError(code, error.message, { stream: 'Data', offset: error.offset, reason: error.reason });
        } else if (error instanceof DocumentError) {
          cached = fieldError('BUDGET_EXCEEDED', error.message, { stream: 'Data', decodeCode: error.code });
        } else if (error instanceof DocFieldError) {
          cached = error;
        } else throw error;
      }
      this.pictures.set(location, cached);
    }
    if (cached instanceof DocFieldError) throw cached;
    if (this.pictureReturnedBytes + cached.bytes > docPictureLimit(this.config, 'maxWordFieldPictureResultBytes', this.config.maxArtifactBytes ?? 256 * 1024 ** 2)) {
      throw fieldError('BUDGET_EXCEEDED', 'Per-field cached picture output exceeds its result-byte budget.');
    }
    this.pictureReturnedBytes += cached.bytes;
    return structuredClone(cached.value);
  }

  measureEqInstruction(entry: unknown): void {
    this.equationReturnedBytes += docEvidenceBytes(entry);
    if (this.equationReturnedBytes > (this.config.maxWordFieldEquationResultBytes ?? this.config.maxArtifactBytes ?? 256 * 1024 ** 2)) {
      throw fieldError('BUDGET_EXCEEDED', 'EQ instruction evidence exceeds its result-byte budget.');
    }
  }

  equation(storagePath: string): DocFieldEquation {
    const requested = storagePath + '/Equation Native';
    let cached = this.equations.get(requested);
    if (!cached) {
      const entry = this.ole.entry(requested);
      const stream = entry && this.ole.stream(entry);
      if (!entry || !stream) throw fieldError('EQUATION_STREAM_MISSING', 'Bound storage has no Equation Native stream.', { storagePath });
      const streamPath = storagePath + '/' + entry.name;
      const max = Math.min(this.config.maxWordFieldEquationBytes ?? 1_000_028, 1_000_028);
      if (stream.size > max || this.equationBytes + stream.size > (this.config.maxWordFieldEquationTotalBytes ?? this.config.maxArtifactBytes ?? 256 * 1024 ** 2)) {
        throw fieldError('BUDGET_EXCEEDED', 'Equation Native stream exceeds its byte budget.', { stream: streamPath, bytes: stream.size });
      }
      this.equationBytes += stream.size;
      const data = readStream(stream, streamPath);
      let decoded;
      try {
        decoded = decodeEquationNative(data);
      } catch (error) {
        if (!(error instanceof EquationError)) throw error;
        throw fieldError('EQUATION_DECODE_FAILED', error.message,
          { stream: streamPath, decodeCode: error.code, offset: error.streamOffset ?? error.offset });
      }
      decoded.provenance.stream = entry.name;
      const value: DocFieldEquation = { stream: streamPath, streamBytes: stream.size, streamSha256: equationHash(data), ...decoded };
      cached = { value, bytes: docEvidenceBytes(value) };
      this.equations.set(requested, cached);
    }
    if (this.equationReturnedBytes + cached.bytes > (this.config.maxWordFieldEquationResultBytes ?? this.config.maxArtifactBytes ?? 256 * 1024 ** 2)) {
      throw fieldError('BUDGET_EXCEEDED', 'Per-field decoded equation output exceeds its result-byte budget.');
    }
    this.equationReturnedBytes += cached.bytes;
    return structuredClone(cached.value);
  }
}
