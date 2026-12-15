import { createHash } from 'node:crypto';
import { DEFAULT_CONFIG } from '../config.js';
import { docByteRange, docPictureBudget, DocPictureError, verifyDocPicfPng } from './doc-picf-png.js';
import type { DocByteRange, DocFieldConfig, DocPictureProperty } from './doc-fields-types.js';
import { OFFICE_CROP_UNITS, officeImageCrop } from '../office/office-image-crop.js';

export { DocPictureError } from './doc-picf-png.js';

const DEFAULT_LIMITS = {
  maxWordPictureDataBytes: DEFAULT_CONFIG.maxInputBytes,
  maxWordPictureBytes: DEFAULT_CONFIG.maxImageBytes,
  maxWordPictureRecords: 512,
  maxWordPictureDepth: 16,
  maxWordPicturePngChunks: 4096,
  maxWordPicturePixels: DEFAULT_CONFIG.maxImagePixels,
  maxWordPictureBitmapBytes: DEFAULT_CONFIG.maxImagePixels * 4,
};
const INLINE_BLIP_PROPERTIES = new Set([0x0104, 0x010F, 0x0186, 0x01C5, 0x0545, 0x0585, 0x05C5, 0x0605]);
const SHAPE_ORDERS = [
  [0xF00A, 0xF00B], [0xF00A, 0xF00B, 0xF122], [0xF00A, 0xF00B, 0xF010], [0xF00A, 0xF00B, 0xF122, 0xF010],
];

interface ArtRecord extends DocByteRange {
  recVer: number;
  recInstance: number;
  recType: number;
  recLen: number;
  inlineBlipProperties?: { propertyId: number; flagsIgnored: true; operandIgnored: true }[];
}

function checkOptions(data: Buffer, child: ArtRecord): void {
  const { offset, recVer, recInstance, recLen } = child;
  if (recVer !== 3 || recInstance * 6 > recLen) throw new DocPictureError('OfficeArt property table header or length is invalid.', offset);
  let complexSize = 0;
  const inlineBlipProperties: NonNullable<ArtRecord['inlineBlipProperties']> = [];
  for (let index = 0; index < recInstance; index++) {
    const at = offset + 8 + index * 6, opid = data.readUInt16LE(at), propertyId = opid & 0x3fff;
    if (INLINE_BLIP_PROPERTIES.has(propertyId)) inlineBlipProperties.push({ propertyId, flagsIgnored: true, operandIgnored: true });
    else if (opid & 0x8000) complexSize += data.readUInt32LE(at + 2);
  }
  if (recInstance * 6 + complexSize !== recLen) throw new DocPictureError('OfficeArt complex properties do not close within their record.', offset);
  child.inlineBlipProperties = inlineBlipProperties;
}

export function docPicfDisplayProperties(data: Buffer, shape: { children: readonly ArtRecord[] }): DocPictureProperty[] {
  const properties: DocPictureProperty[] = [];
  for (const child of shape.children) {
    const propertySource = child.recType === 0xF00B ? 'shapePrimaryOptions' : 'shapeTertiaryOptions1';
    if (!child.inlineBlipProperties?.length) continue;
    for (let index = 0; index < child.recInstance; index++) {
      const at = child.offset + 8 + index * 6, propertyId = data.readUInt16LE(at) & 0x3fff;
      if (INLINE_BLIP_PROPERTIES.has(propertyId)) properties.push({ propertyId, propertySource, propertyRange: docByteRange(at, at + 6) });
    }
  }
  return properties;
}

function docPicfCrop(data: Buffer, children: readonly ArtRecord[]) {
  const sides = new Map<number, number>();
  for (const child of children) {
    if (child.recType !== 0xF00B && child.recType !== 0xF122) continue;
    for (let index = 0; index < child.recInstance; index++) {
      const at = child.offset + 8 + index * 6, opid = data.readUInt16LE(at), property = opid & 0x3fff;
      if (property < 0x0100 || property > 0x0103) continue;
      const value = data.readInt32LE(at + 2);
      if (opid !== property || sides.has(property) && sides.get(property) !== value) return null;
      sides.set(property, value);
    }
  }
  return officeImageCrop([0x0102, 0x0100, 0x0103, 0x0101].map(property => (sides.get(property) ?? 0) * OFFICE_CROP_UNITS / 65_536));
}

export function decodeDocPicfPng(data: Buffer, offset: number, config: DocFieldConfig = {}) {
  if (!Buffer.isBuffer(data)) throw new DocPictureError('Word picture Data stream must be a Buffer.');
  if (!Number.isSafeInteger(offset) || offset < 0 || offset >= data.length) {
    throw new DocPictureError('Word picture offset must be an integer inside Data.');
  }
  if (config === null || typeof config !== 'object' || Array.isArray(config)) {
    throw new DocPictureError('Word picture configuration must be a mapping.');
  }
  const resolvedPixels = config.maxWordPicturePixels ?? config.maxImagePixels ?? DEFAULT_LIMITS.maxWordPicturePixels;
  const limits = {
    ...DEFAULT_LIMITS,
    maxWordPictureDataBytes: config.maxWordPictureDataBytes ?? config.maxInputBytes ?? DEFAULT_LIMITS.maxWordPictureDataBytes,
    maxWordPictureBytes: config.maxWordPictureBytes ?? config.maxImageBytes ?? DEFAULT_LIMITS.maxWordPictureBytes,
    maxWordPicturePixels: resolvedPixels,
    maxWordPictureBitmapBytes: config.maxWordPictureBitmapBytes ?? Math.max(DEFAULT_LIMITS.maxWordPictureBitmapBytes, resolvedPixels * 4),
  };
  for (const key of Object.keys(limits) as (keyof typeof limits)[]) {
    const value = key in config ? config[key] : limits[key];
    if (value === undefined || !Number.isSafeInteger(value) || value <= 0) throw new DocPictureError('Word picture budgets must be positive integers.');
    limits[key] = value;
  }
  docPictureBudget(data.length > limits.maxWordPictureDataBytes, 'Data bytes');
  function requireRange(start: number, size: number, end: number) {
    if (start < offset || size < 0 || start + size > end) {
      throw new DocPictureError('Word picture structure exceeds its enclosing byte range.', start);
    }
  }
  requireRange(offset, 68, data.length);
  const lcb = data.readInt32LE(offset), cbHeader = data.readUInt16LE(offset + 4), mm = data.readInt16LE(offset + 6);
  if (lcb < 68) throw new DocPictureError('PICF length is shorter than its header.', offset);
  requireRange(offset, lcb, data.length);
  docPictureBudget(lcb > limits.maxWordPictureBytes, 'PICF bytes');
  if (cbHeader !== 68) throw new DocPictureError('PICF cbHeader must be 68.', offset + 4);
  if (mm !== 0x64) throw new DocPictureError('PICF storage format has no verified PNG decoder.', offset + 6, 'unsupported');
  const end = offset + lcb;
  let recordCount = 0;
  function record(start: number, parentEnd: number, depth: number): ArtRecord {
    docPictureBudget(depth > limits.maxWordPictureDepth, 'OfficeArt depth');
    docPictureBudget(++recordCount > limits.maxWordPictureRecords, 'OfficeArt record count');
    requireRange(start, 8, parentEnd);
    const header = data.readUInt16LE(start), recType = data.readUInt16LE(start + 2), recLen = data.readUInt32LE(start + 4);
    requireRange(start + 8, recLen, parentEnd);
    return { ...docByteRange(start, start + 8 + recLen), recVer: header & 15, recInstance: header >>> 4, recType, recLen };
  }
  const shape = record(offset + 68, end, 1);
  if (shape.recVer !== 15 || shape.recInstance || shape.recType !== 0xF004) {
    throw new DocPictureError('PICF has no supported inline shape container.', shape.offset, 'unsupported');
  }
  const children: ArtRecord[] = [];
  for (let cursor = shape.offset + 8; cursor < shape.endExclusive;) {
    const child = record(cursor, shape.endExclusive, 2);
    const { recType, recVer, recInstance, recLen } = child;
    if (recType === 0xF00A) {
      if (recVer !== 2 || recInstance !== 75 || recLen !== 8) {
        throw new DocPictureError('Inline shape is not a verified picture-frame FSP.', cursor, 'unsupported');
      }
    } else if (recType === 0xF00B || recType === 0xF122) {
      checkOptions(data, child);
    } else if (recType === 0xF010) {
      if (recVer || recInstance || recLen !== 4) throw new DocPictureError('DOC client anchor profile is unsupported.', cursor, 'unsupported');
    } else {
      throw new DocPictureError('Inline shape child has no verified decoder (nested containers included).', cursor, 'unsupported');
    }
    children.push(child);
    cursor = child.endExclusive;
  }
  if (!SHAPE_ORDERS.some(order => order.length === children.length && order.every((type, index) => children[index]!.recType === type))) {
    throw new DocPictureError('Inline shape record order or multiplicity is unsupported.', shape.offset, 'unsupported');
  }
  const fbse = record(shape.endExclusive, end, 1), cursor = fbse.offset;
  if (fbse.recVer !== 2 || fbse.recInstance !== 6 || fbse.recType !== 0xF007) {
    throw new DocPictureError('Inline picture requires an embedded PNG FBSE.', cursor, 'unsupported');
  }
  if (fbse.endExclusive !== end) {
    throw new DocPictureError('PICF must contain exactly one FBSE with no trailing records.', fbse.endExclusive, 'unsupported');
  }
  requireRange(cursor + 8, 36, end);
  const btWin32 = data[cursor + 8]!, btMacOS = data[cursor + 9]!, uid = data.toString('hex', cursor + 10, cursor + 26);
  const tag = data.readUInt16LE(cursor + 26), blipSize = data.readUInt32LE(cursor + 28), cRef = data.readUInt32LE(cursor + 32);
  const foDelay = data.readUInt32LE(cursor + 36), cbName = data[cursor + 41]!;
  if (btWin32 !== 6 || btMacOS !== 6) throw new DocPictureError('FBSE platform types are not both PNG.', cursor + 8, 'unsupported');
  if (cbName % 2 || cbName > 254) throw new DocPictureError('FBSE name length is invalid.', cursor + 41);
  const blipOffset = cursor + 44 + cbName;
  requireRange(cursor + 44, cbName, end);
  if (cbName && data.readUInt16LE(blipOffset - 2)) throw new DocPictureError('FBSE name is not null terminated.', cursor + 44);
  if (!blipSize) throw new DocPictureError('FBSE has no embedded BLIP.', cursor + 28, 'unsupported');
  if (36 + cbName + blipSize !== fbse.recLen) throw new DocPictureError('FBSE size does not match its embedded BLIP extent.', cursor + 28);
  const blip = record(blipOffset, end, 2);
  if (blip.recType !== 0xF01E || blip.recVer || (blip.recInstance !== 0x6E0 && blip.recInstance !== 0x6E1)) {
    throw new DocPictureError('Embedded BLIP has no verified PNG profile.', blip.offset, 'unsupported');
  }
  if (blip.byteLength !== blipSize || blip.endExclusive !== end) {
    throw new DocPictureError('Embedded BLIP does not close at its FBSE boundary.', blip.offset);
  }
  const uidLength = blip.recInstance === 0x6E0 ? 16 : 32, payloadStart = blip.offset + 8 + uidLength + 1;
  requireRange(blip.offset + 8, uidLength + 1, end);
  const png = verifyDocPicfPng(data, payloadStart, end, limits), payload = data.subarray(payloadStart, end);
  return { payload, sha256: createHash('sha256').update(payload).digest('hex'), width: png.width, height: png.height,
    mediaType: 'image/png' as const, profile: 'picf-mm-shape-single-fbse-png-rgb8-v1', crop: docPicfCrop(data, children),
    ranges: { picf: docByteRange(offset, end), picfHeader: docByteRange(offset, offset + 68),
      officeArt: docByteRange(offset + 68, end), shape: docByteRange(shape.offset, shape.endExclusive),
      fbse: docByteRange(fbse.offset, end), blip: docByteRange(blip.offset, end), png: docByteRange(payloadStart, end) },
    picf: { offset, lcb, cbHeader, mm }, shape: { ...shape, children },
    fbse: { ...fbse, btWin32, btMacOS, uid, tag, blipSize, cRef, foDelay, foDelayIgnored: true, cbName },
    blip: { ...blip, uidLength, uid1: data.toString('hex', blip.offset + 8, blip.offset + 24),
      uid2: uidLength === 32 ? data.toString('hex', blip.offset + 24, blip.offset + 40) : null, tag: data[payloadStart - 1]! },
    png, officeArtRecordCount: recordCount };
}
