import { createHash } from 'node:crypto';
import sharp from 'sharp';

export interface WordImageLimits { maxImagePixels: number; maxImageDimension: number }

export type WordImageBackend = 'sharp' | 'pillow';

export type WordImagePlan =
  | { status: 'ready'; backend: WordImageBackend; width: number; height: number; provenance: Record<string, unknown> }
  | { status: 'too-large'; message: string }
  | { status: 'unavailable'; details: Record<string, unknown> };

const WORD_METAFILE_POLICY = 'word-metafile-300dpi-min256-v1';
const WORD_METAFILE_DPI = 300;
const WORD_METAFILE_MIN_LONG_EDGE = 256;
const WORD_STANDARD_WMF_POLICY = 'word-standard-wmf-window-1024-v1';
const BUDGET_MESSAGE = 'Word static image pixel or dimension budget exceeded.';
const MAX_WMF_PADDING = 1024 * 1024;

class Unreadable extends Error {
  constructor(message: string, readonly stage: 'identify' | 'decode', readonly reason: string) { super(message); }
}
class OverBudget extends Error {}

function invalid(message: string, stage: 'identify' | 'decode' = 'identify', reason = 'format-unrecognized-or-invalid'): never {
  throw new Unreadable(message, stage, reason);
}

function checkBudget(width: number, height: number, limits: WordImageLimits): void {
  if (width <= 0 || height <= 0 || width * height > limits.maxImagePixels || Math.max(width, height) > limits.maxImageDimension) {
    throw new OverBudget(BUDGET_MESSAGE);
  }
}

function roundHalfEven(value: number): number {
  const floor = Math.floor(value), fraction = value - floor;
  return fraction < 0.5 ? floor : fraction > 0.5 ? floor + 1 : floor % 2 === 0 ? floor : floor + 1;
}

function fitBudget(requested: readonly [number, number], limits: WordImageLimits): [number, number] {
  const { maxImagePixels: pixels, maxImageDimension: dimension } = limits;
  if (pixels < 1 || dimension < 1) throw new OverBudget(BUDGET_MESSAGE);
  const factor = Math.min(1, dimension / Math.max(...requested), Math.sqrt(pixels / (requested[0] * requested[1])));
  const size: [number, number] = [Math.max(1, Math.trunc(requested[0] * factor)), Math.max(1, Math.trunc(requested[1] * factor))];
  if (size[0] * size[1] > pixels) {
    const axis = size[0] >= size[1] ? 0 : 1;
    size[axis] = Math.max(1, Math.floor(pixels / size[1 - axis]!));
  }
  checkBudget(size[0], size[1], limits);
  return size;
}

function isStandardWmf(data: Buffer): boolean {
  return data.length >= 4 && (data[0] === 1 || data[0] === 2) && data[1] === 0 && data[2] === 9 && data[3] === 0;
}

function standardWmf(data: Buffer, limits: WordImageLimits) {
  const unverified = (message: string) => invalid(message, 'identify', 'standard-wmf-frame-or-records-unverified');
  if (data.length < 18) return unverified('Standard WMF header is inconsistent.');
  const version = data.readUInt16LE(4), words = data.readUInt32LE(6), maxRecord = data.readUInt32LE(12), parameters = data.readUInt16LE(16);
  if (version !== 0x100 && version !== 0x300 || words < 12 || words * 2 > data.length || parameters || maxRecord < 3) {
    unverified('Standard WMF header is inconsistent.');
  }
  const end = words * 2;
  let padding = data.length - end;
  const zeroFrom = (start: number) => { for (let at = start; at < data.length; at++) if (data[at]) return false; return true; };
  if (padding > MAX_WMF_PADDING || !zeroFrom(end)) unverified('Standard WMF has unverified trailing data.');
  const mapping = new Set([0x03, 0x0d, 0x0e, 0x0f, 0x10, 0x11, 0x12, 0x27, 0x49]);
  const preamble = new Set([0x02, 0x06, 0x01, 0x2e, 0xfc, 0x2d, 0x26, 0x0b, 0x0c]);
  const canonical = new Map([[0x00, 0x0000], [0x0b, 0x020b], [0x0c, 0x020c], [0x26, 0x0626]]);
  let position = 18, records = 0, actualMax = 0, ended = false;
  let origin: [number, number] | undefined, extent: [number, number] | undefined;
  while (position < end) {
    if (position + 6 > end) unverified('Standard WMF record is truncated.');
    const size = data.readUInt32LE(position), type = data.readUInt16LE(position + 4), opcode = type & 0xff;
    if (++records > 100_000 || size < 3 || position + size * 2 > end) unverified('Standard WMF record bounds are invalid.');
    actualMax = Math.max(actualMax, size);
    if (mapping.has(opcode)) unverified('Standard WMF mapping changes have no verified frame.');
    if (canonical.has(opcode) && type !== canonical.get(opcode)) unverified('Standard WMF framing or escape record has a noncanonical type.');
    if (!extent && !preamble.has(opcode)) unverified('Standard WMF drawing precedes its verified frame.');
    if (extent && !origin && !preamble.has(opcode)) origin = [0, 0];
    if (opcode === 0x26) {
      if (size < 5) unverified('Standard WMF escape record is truncated.');
      const escape = data.readUInt16LE(position + 6), count = data.readUInt16LE(position + 8);
      if (escape !== 15 || 10 + count > size * 2 || size * 2 - (10 + count) > 1) unverified('Standard WMF escape record is not a bounded comment.');
    }
    if (opcode === 0x0b || opcode === 0x0c) {
      if (size !== 5) unverified('Standard WMF window record is invalid.');
      const value: [number, number] = [data.readInt16LE(position + 8), data.readInt16LE(position + 6)];
      if (opcode === 0x0b) {
        if (origin) unverified('Standard WMF window origin changes have no verified frame.');
        origin = value;
      } else {
        if (extent) unverified('Standard WMF window extent changes have no verified frame.');
        extent = value;
      }
    }
    position += size * 2;
    if (opcode === 0) {
      padding += end - position;
      if (padding > MAX_WMF_PADDING) unverified('Standard WMF EOF padding exceeds its total byte budget.');
      for (let at = position; at < end; at++) if (data[at]) unverified('Standard WMF end record is invalid.');
      if (size !== 3) unverified('Standard WMF end record is invalid.');
      ended = true;
      break;
    }
  }
  if (!ended || actualMax !== maxRecord || !extent || Math.min(...extent) <= 0) {
    return unverified('Standard WMF has no verified positive logical frame.');
  }
  origin ??= [0, 0];
  const bounds = [origin[0], origin[1], origin[0] + extent[0], origin[1] + extent[1]];
  if (Math.min(...bounds) < -32768 || Math.max(...bounds) > 32767) {
    unverified('Standard WMF frame cannot be represented by a placeable wrapper.');
  }
  if (data[0] !== 1 || Math.floor(extent[0] * 72 / 1000) <= 0 || Math.floor(extent[1] * 72 / 1000) <= 0) {
    unverified('Standard WMF has no frame that the metafile renderer accepts.');
  }
  const longest = Math.max(...extent);
  const requested: [number, number] = [Math.max(1, roundHalfEven(extent[0] * 1024 / longest)), Math.max(1, roundHalfEven(extent[1] * 1024 / longest))];
  const size = fitBudget(requested, limits);
  return { width: size[0], height: size[1], extent, rasterization: {
    policy: WORD_STANDARD_WMF_POLICY, backend: 'pillow-wmf', logicalBounds: bounds, requestedLongEdge: 1024,
    requestedWidth: requested[0], requestedHeight: requested[1], budgetLimited: size[0] !== requested[0] || size[1] !== requested[1],
    width: size[0], height: size[1], ignoredTrailingZeroPaddingBytes: padding } };
}

function metafileHeader(data: Buffer) {
  if (data.length < 44) return invalid('Metafile header is truncated.');
  let spans: [number, number], inch: [number, number], size: [number, number], dpi: number | [number, number];
  if (data.readUInt32LE(0) === 0x9ac6cdd7 && data.readUInt16LE(4) === 0) {
    const units = data.readUInt16LE(14);
    if (!units) return invalid('Placeable WMF states no units per inch.');
    spans = [data.readInt16LE(10) - data.readInt16LE(6), data.readInt16LE(12) - data.readInt16LE(8)];
    size = [Math.floor(spans[0] * 72 / units), Math.floor(spans[1] * 72 / units)];
    inch = [units, units];
    dpi = 72;
    if (data.readUInt32LE(22) !== 0x00090001) return invalid('Placeable WMF wraps no standard metafile header.');
  } else if (data.readUInt32LE(0) === 1 && data.toString('latin1', 40, 44) === ' EMF') {
    spans = [data.readInt32LE(16) - data.readInt32LE(8), data.readInt32LE(20) - data.readInt32LE(12)];
    const frame = [data.readInt32LE(32) - data.readInt32LE(24), data.readInt32LE(36) - data.readInt32LE(28)];
    if (!frame[0] || !frame[1]) return invalid('EMF frame has no extent.');
    size = spans;
    inch = [2540 * spans[0] / frame[0]!, 2540 * spans[1] / frame[1]!];
    dpi = inch[0] === inch[1] ? inch[0] : inch;
  } else return invalid('Unsupported metafile format.');
  if (size[0] <= 0 || size[1] <= 0) return invalid('Metafile has no positive native raster.');
  return { spans, inch, size, dpi };
}

function metafile(data: Buffer, limits: WordImageLimits) {
  const header = metafileHeader(data);
  const physical: [number, number] = [header.spans[0] / header.inch[0], header.spans[1] / header.inch[1]];
  if (physical.some(value => !Number.isFinite(value) || value <= 0)) {
    invalid('Metafile has no positive finite physical frame.', 'decode', 'pixel-decode-failed');
  }
  const dpi = Math.max(WORD_METAFILE_DPI, WORD_METAFILE_MIN_LONG_EDGE / Math.max(...physical));
  const requested: [number, number] = [Math.max(1, Math.trunc(physical[0] * dpi)), Math.max(1, Math.trunc(physical[1] * dpi))];
  const longAxis = physical[0] >= physical[1] ? 0 : 1;
  requested[longAxis] = Math.max(WORD_METAFILE_MIN_LONG_EDGE, requested[longAxis]!);
  const size = fitBudget(requested, limits);
  return { ...header, width: size[0], height: size[1], rasterization: {
    policy: WORD_METAFILE_POLICY, backend: 'pillow-wmf', requestedDpi: WORD_METAFILE_DPI, minimumLongEdge: WORD_METAFILE_MIN_LONG_EDGE,
    requestedWidth: requested[0], requestedHeight: requested[1], budgetLimited: size[0] !== requested[0] || size[1] !== requested[1],
    width: size[0], height: size[1], dpiX: size[0] / physical[0], dpiY: size[1] / physical[1],
    physicalWidthInches: physical[0], physicalHeightInches: physical[1] } };
}

const RASTER_SIGNATURES: [string, string, (data: Buffer) => boolean][] = [
  ['PNG', 'image/png', data => data.length >= 8 && data.readUInt32BE(0) === 0x89504e47 && data.readUInt32BE(4) === 0x0d0a1a0a],
  ['JPEG', 'image/jpeg', data => data.length >= 3 && data[0] === 0xff && data[1] === 0xd8 && data[2] === 0xff],
  ['GIF', 'image/gif', data => data.length >= 6 && /^GIF8[79]a$/.test(data.toString('latin1', 0, 6))],
  ['TIFF', 'image/tiff', data => data.length >= 4 && (data.readUInt32BE(0) === 0x49492a00 || data.readUInt32BE(0) === 0x4d4d002a)],
  ['WEBP', 'image/webp', data => data.length >= 12 && data.toString('latin1', 0, 4) === 'RIFF' && data.toString('latin1', 8, 12) === 'WEBP'],
];

function tiffDpi(data: Buffer, start: number): [number, number] | undefined {
  if (start + 8 > data.length) return undefined;
  const order = data.readUInt16BE(start);
  if (order !== 0x4949 && order !== 0x4d4d) return undefined;
  const little = order === 0x4949;
  const u16 = (at: number) => little ? data.readUInt16LE(at) : data.readUInt16BE(at);
  const u32 = (at: number) => little ? data.readUInt32LE(at) : data.readUInt32BE(at);
  if (u16(start + 2) !== 42) return undefined;
  const directory = start + u32(start + 4);
  if (directory + 2 > data.length) return undefined;
  const end = directory + 2 + u16(directory) * 12;
  if (end > data.length) return undefined;
  let x: number | undefined, y: number | undefined, unit = 2;
  for (let entry = directory + 2; entry < end; entry += 12) {
    const tag = u16(entry), type = u16(entry + 2);
    if (u32(entry + 4) !== 1) continue;
    if (tag === 0x128 && type === 3) unit = u16(entry + 8);
    else if ((tag === 0x11a || tag === 0x11b) && type === 5) {
      const at = start + u32(entry + 8);
      if (at + 8 > data.length) continue;
      const denominator = u32(at + 4), value = denominator ? u32(at) / denominator : undefined;
      if (tag === 0x11a) x = value;
      else y = value;
    }
  }
  const scale = unit === 2 ? 1 : unit === 3 ? 2.54 : 0;
  if (!scale || x === undefined || !(x > 0)) return undefined;
  return [x * scale, (y !== undefined && y > 0 ? y : x) * scale];
}

function jpegExif(data: Buffer): number | undefined {
  for (let at = 2; at + 4 <= data.length;) {
    if (data[at] !== 0xff) return undefined;
    const marker = data[at + 1]!;
    if (marker === 0xff) {
      at++;
      continue;
    }
    if (marker === 0xda || marker === 0xd9) return undefined;
    if (marker === 0x01 || marker >= 0xd0 && marker <= 0xd7) {
      at += 2;
      continue;
    }
    const length = data.readUInt16BE(at + 2);
    if (length < 2) return undefined;
    if (marker === 0xe1 && length >= 8 && data.toString('latin1', at + 4, at + 10) === 'Exif\0\0') return at + 10;
    at += 2 + length;
  }
  return undefined;
}

function rasterDpi(format: string, data: Buffer): [number, number] | undefined {
  let dpi: [number, number] | undefined;
  if (format === 'TIFF') dpi = tiffDpi(data, 0);
  else if (format === 'PNG') {
    for (let at = 8; at + 12 <= data.length;) {
      const length = data.readUInt32BE(at), type = data.toString('latin1', at + 4, at + 8);
      if (type === 'IDAT' || at + 12 + length > data.length) break;
      if (type === 'pHYs' && length === 9 && data[at + 16] === 1) dpi = [data.readUInt32BE(at + 8) * 0.0254, data.readUInt32BE(at + 12) * 0.0254];
      at += 12 + length;
    }
  } else if (format === 'JPEG') {
    if (data.length >= 18 && data.readUInt16BE(2) === 0xffe0 && data.toString('latin1', 6, 11) === 'JFIF\0') {
      const unit = data[13], x = data.readUInt16BE(14), y = data.readUInt16BE(16);
      if (unit === 1) dpi = [x, y];
      else if (unit === 2) dpi = [x * 2.54, y * 2.54];
    }
    if (!dpi) {
      const exif = jpegExif(data);
      if (exif !== undefined) dpi = tiffDpi(data, exif);
    }
  }
  return dpi && dpi[0] > 0 && dpi[1] > 0 ? dpi : undefined;
}

function bitmap(data: Buffer): { width: number; height: number; dpi?: [number, number] } {
  if (data.length < 26) return invalid('Bitmap header is truncated.');
  const header = data.readUInt32LE(14);
  let width: number, height: number, perMetre = [0, 0];
  if (header === 12) {
    width = data.readUInt16LE(18);
    height = data.readUInt16LE(20);
  } else if ([40, 52, 56, 64, 108, 124].includes(header) && data.length >= 14 + header) {
    width = data.readInt32LE(18);
    height = Math.abs(data.readInt32LE(22));
    perMetre = [data.readInt32LE(38), data.readInt32LE(42)];
  } else return invalid('Bitmap header type is unsupported.');
  if (width <= 0 || height <= 0) return invalid('Bitmap dimensions are invalid.');
  return { width, height,
    ...(perMetre[0]! > 0 && perMetre[1]! > 0 && { dpi: [perMetre[0]! / 39.3701, perMetre[1]! / 39.3701] as [number, number] }) };
}

function signatureFormat(data: Buffer): string | null {
  if (data.length >= 44 && data.readUInt32LE(0) === 1 && data.toString('latin1', 40, 44) === ' EMF') return 'EMF';
  if (data.length >= 4 && data.readUInt32LE(0) === 0x9ac6cdd7 || isStandardWmf(data)) return 'WMF';
  if (data.length >= 2 && data[0] === 0x42 && data[1] === 0x4d) return 'BMP';
  return RASTER_SIGNATURES.find(([, , matches]) => matches(data))?.[0] ?? null;
}

export async function planWordImage(data: Buffer, limits: WordImageLimits, metafileRenderer: boolean): Promise<WordImagePlan> {
  const sourceBytes = data.length, sourceSha256 = createHash('sha256').update(data).digest('hex');
  const format = signatureFormat(data);
  try {
    const evidence = (sourceFormat: string, sourceMediaType: string, isVector: boolean, width: number, height: number, basis: string) =>
      ({ sourceFormat, sourceMediaType, sourceBytes, sourceSha256, isVector, sourceWidth: width, sourceHeight: height, sourceDimensionsBasis: basis });
    if (format === 'WMF' || format === 'EMF') {
      const standard = isStandardWmf(data);
      const plan = standard ? standardWmf(data, limits) : metafile(data, limits);
      if (!metafileRenderer) invalid('No metafile renderer is available on this platform.', 'decode', 'metafile-renderer-unavailable');
      const provenance: Record<string, unknown> = 'extent' in plan
        ? { ...evidence('WMF', 'image/wmf', true, plan.extent[0], plan.extent[1], 'wmf-window-logical-units'), sourceContainer: 'standard-wmf' }
        : { ...evidence(format, format === 'EMF' ? 'image/emf' : 'image/wmf', true, plan.size[0], plan.size[1], 'metafile-native-raster'),
          ...(typeof plan.dpi === 'number' ? plan.dpi > 0 && Number.isFinite(plan.dpi) : plan.dpi.every(value => value > 0 && Number.isFinite(value))) && { sourceDpi: plan.dpi } };
      provenance.rasterization = plan.rasterization;
      return { status: 'ready', backend: 'pillow', width: plan.width, height: plan.height, provenance };
    }
    if (format === 'BMP') {
      const { width, height, dpi } = bitmap(data);
      checkBudget(width, height, limits);
      return { status: 'ready', backend: 'pillow', width, height,
        provenance: { ...evidence('BMP', 'image/bmp', false, width, height, 'decoded-pixels'), ...(dpi && { sourceDpi: dpi }) } };
    }
    const raster = RASTER_SIGNATURES.find(([name]) => name === format);
    if (!raster) return invalid('Image signature is not recognized.');
    let metadata;
    try { metadata = await sharp(data, { limitInputPixels: false, pages: 1, animated: false }).metadata(); }
    catch { return invalid('Image header cannot be read.'); }
    const width = metadata.width ?? 0, height = metadata.pageHeight ?? metadata.height ?? 0;
    if (!width || !height) return invalid('Image dimensions are unavailable.');
    checkBudget(width, height, limits);
    const dpi = rasterDpi(raster[0], data);
    return { status: 'ready', backend: 'sharp', width, height,
      provenance: { ...evidence(raster[0], raster[1], false, width, height, 'decoded-pixels'), ...(dpi && { sourceDpi: dpi }) } };
  } catch (error) {
    if (error instanceof OverBudget) return { status: 'too-large', message: error.message };
    if (!(error instanceof Unreadable)) throw error;
    return { status: 'unavailable', details: { backend: 'word-image-reader', sourceFormat: format, sourceBytes, sourceSha256,
      failureStage: error.stage, failureReason: error.reason, message: error.message } };
  }
}
