import type { OfficeArtFrame } from './binary-art.js';
import { isStandardWmf, placeableWmf, validateEmf, visitWmf } from './office-metafile.js';

class InvalidMetafile extends Error {}
function invalid(): never { throw new InvalidMetafile(); }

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
    const chunks: Buffer[] = [];
    let next = 18, total = 0, records = 0, length = 0, checksum = 0;
    const { end, maximum } = visitWmf(raw, 0, invalid, undefined, {
      // MS-WMF 2.3.6.25. Accept only a complete contiguous prefix of
      // enhanced-metafile comments. Never pass nested escapes to playback.
      enhanced(at, bytes) {
        if (at !== next || bytes < 34 || raw.readUInt32LE(at + 14) !== 1 || raw.readUInt32LE(at + 18) !== 0x10000
          || raw.readUInt32LE(at + 24) !== 0) invalid();
        const count = raw.readUInt32LE(at + 28), size = raw.readUInt32LE(at + 32);
        const rest = raw.readUInt32LE(at + 36), sum = raw.readUInt32LE(at + 40);
        const check = raw.readUInt16LE(at + 22);
        if (!chunks.length) { total = sum; records = count; checksum = check; }
        if (!size || size > 8192 || size % 2 || bytes !== 34 + size || count !== records || chunks.length >= records
          || sum !== total || sum > raw.length || length + size + rest !== total || check && check !== checksum) invalid();
        chunks.push(raw.subarray(at + 44, at + 44 + size));
        next = at + 44 + size;
        length += size;
      },
    });
    if (end !== declaredBytes) return;
    if (chunks.length) {
      if (chunks.length !== records || length !== total || total < 108 || total % 4) return;
      const data = Buffer.concat(chunks, total);
      if (data.readUInt32LE(0) !== 1 || data.readUInt32LE(40) !== 0x464d4520 || validateEmf(data, invalid) !== total) return;
      let xor = 0xffff, sum = 0;
      for (let at = 0; at < total; at += 2) xor ^= data.readUInt16LE(at);
      for (let at = 0; at < end; at += 2) sum = (sum + raw.readUInt16LE(at)) & 0xffff;
      // Some writers store a whole-WMF balancing word in the first
      // comment. Record the observed checksum convention separately.
      if (xor !== checksum && sum !== 0) return;
      return { data, details: { frame, container: 'embedded-emf', records, ...(trailingBytes && { trailingBytes }),
        integrity: xor === checksum ? 'emf-xor-complement' : 'wmf-word-sum-zero' } };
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
