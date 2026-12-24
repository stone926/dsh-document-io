import type { OfficeArtFrame } from './binary-art.js';
import { emfPreviewRepair, hasPlaceableWmfHeader, isStandardWmf, placeableWmf, validateEmf, visitWmf } from './office-metafile.js';

class InvalidMetafile extends Error {}
function invalid(): never { throw new InvalidMetafile(); }

export interface ExtractedWmfEmf {
  data: Buffer;
  records: number;
  integrity: 'emf-xor-complement' | 'wmf-word-sum-zero';
  end: number;
  maximum: number;
}

// MS-WMF 2.3.6.25. Accept only a complete contiguous prefix of
// enhanced-metafile comments starting right after the 18-byte WMF header.
function extractWmfWithEmbeddedEmf(raw: Buffer, start: number, declaredEnd: number): { end: number; maximum: number; emf?: Omit<ExtractedWmfEmf, 'end' | 'maximum'> } {
  const chunks: Buffer[] = [];
  let next = start + 18, total = 0, records = 0, length = 0, checksum = 0;
  const { end, maximum } = visitWmf(raw, start, invalid, undefined, {
    enhanced(at, bytes) {
      if (at !== next || bytes < 34 || raw.readUInt32LE(at + 14) !== 1 || raw.readUInt32LE(at + 18) !== 0x10000
        || raw.readUInt32LE(at + 24) !== 0) invalid();
      const count = raw.readUInt32LE(at + 28), size = raw.readUInt32LE(at + 32);
      const rest = raw.readUInt32LE(at + 36), sum = raw.readUInt32LE(at + 40);
      const check = raw.readUInt16LE(at + 22);
      if (!chunks.length) { total = sum; records = count; checksum = check; }
      if (!size || size > 8192 || size % 2 || bytes !== 34 + size || count !== records || chunks.length >= records
        || sum !== total || sum > raw.length - start || length + size + rest !== total || check && check !== checksum) invalid();
      chunks.push(raw.subarray(at + 44, at + 44 + size));
      next = at + 44 + size;
      length += size;
    },
  });
  if (end !== declaredEnd) invalid();
  if (!chunks.length) return { end, maximum };
  if (chunks.length !== records || length !== total || total < 108 || total % 4) invalid();
  const data = Buffer.concat(chunks, total);
  const candidate = emfPreviewRepair(data).data;
  if (candidate.readUInt32LE(0) !== 1 || candidate.readUInt32LE(40) !== 0x464d4520 || validateEmf(candidate, invalid) !== total) invalid();
  let xor = 0xffff, sum = 0;
  for (let at = 0; at < total; at += 2) xor ^= data.readUInt16LE(at);
  for (let at = start; at < end; at += 2) sum = (sum + raw.readUInt16LE(at)) & 0xffff;
  // Some writers store a whole-WMF balancing word in the first
  // comment. Record the observed checksum convention separately.
  if (xor !== checksum && sum !== 0) invalid();
  return { end, maximum, emf: { data, records, integrity: xor === checksum ? 'emf-xor-complement' : 'wmf-word-sum-zero' } };
}

export function extractPlaceableWmfEmf(data: Buffer): ExtractedWmfEmf | undefined {
  if (!hasPlaceableWmfHeader(data) || !isStandardWmf(data, 22)) return;
  const declaredBytes = data.readUInt32LE(22 + 6) * 2;
  if (declaredBytes < 24 || 22 + declaredBytes > data.length) return;
  try {
    const result = extractWmfWithEmbeddedEmf(data, 22, 22 + declaredBytes);
    if (result.emf) return { ...result.emf, end: result.end, maximum: result.maximum };
  } catch (error) {
    if (!(error instanceof InvalidMetafile)) throw error;
  }
}

// A WMF in a BLIP can have a verified enclosing clip even when its drawing
// commands change logical windows. The standalone renderer still receives a
// separately validated single container. Keep the BLIP digest in evidence.
export function framedOfficeArtWmf(raw: Buffer, frame?: OfficeArtFrame) {
  if (!frame || !isStandardWmf(raw) || frame.bounds.length !== 4) return;
  const { width, height, bounds } = frame;
  const w = bounds[2]! - bounds[0]!, h = bounds[3]! - bounds[1]!;
  if (!bounds.every(x => Number.isSafeInteger(x) && x >= -32768 && x <= 32767)
    || w <= 0 || h <= 0 || width <= 0 || height <= 0
    || Math.abs(w * height - h * width) > Math.max(width, height)) return;
  try {
    // An OfficeArt record can be larger than the WMF it contains. Only
    // the declared, complete WMF is eligible for isolated playback.
    if (raw.length < 18) return;
    const declaredBytes = raw.readUInt32LE(6) * 2;
    if (declaredBytes < 24 || declaredBytes > raw.length || raw.length - declaredBytes > 1024 * 1024) return;
    const trailingBytes = raw.length - declaredBytes;
    if (trailingBytes) raw = raw.subarray(0, declaredBytes);
    const { end, maximum, emf } = extractWmfWithEmbeddedEmf(raw, 0, declaredBytes);
    if (emf) {
      return { data: emf.data, details: { frame, container: 'embedded-emf', records: emf.records, ...(trailingBytes && { trailingBytes }),
        integrity: emf.integrity } };
    }
    const declared = raw.readUInt32LE(12);
    // The bounds come from OfficeArtMetafileHeader. Choose the synthetic
    // placeable unit so its longer side renders at about 1024px at 300 DPI.
    const units = Math.max(1, Math.round(Math.max(w, h) * 300 / 1024));
    const data = placeableWmf(raw.subarray(0, end), bounds, units);
    if (maximum !== declared) data.writeUInt32LE(maximum, 22 + 12);
    return { data, details: { frame, container: 'officeart-placeable-wmf', ...(trailingBytes && { trailingBytes }),
      ...(maximum !== declared && { declaredMaximumWords: declared, actualMaximumWords: maximum }) } };
  } catch (error) {
    if (!(error instanceof InvalidMetafile)) throw error;
  }
}
