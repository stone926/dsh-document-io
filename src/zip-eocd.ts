export interface ZipEndOptions {
  /** Maximum all-zero trailing bytes allowed after the EOCD comment when the central directory ends at EOCD. */
  maxTrailingZeroBytes?: number;
}

export type ZipEndResult =
  | { ok: true; offset: number }
  | { ok: false; reason: 'missing' | 'ambiguous' };

const EOCD_SIGNATURE = 0x06054b50;
const EOCD_MIN_BYTES = 22;
const MAX_COMMENT_BYTES = 0xffff;

/**
 * Locate the ZIP End of Central Directory (EOCD) record.
 *
 * When `maxTrailingZeroBytes` is positive, accepts an all-zero suffix after the
 * declared archive comment provided the central directory still ends strictly at
 * the EOCD offset and no second padded candidate creates ambiguity.
 */
export function findZipEndOfCentralDirectory(bytes: Buffer, options: ZipEndOptions = {}): ZipEndResult {
  const paddingLimit = Math.max(0, options.maxTrailingZeroBytes ?? 0);
  const minOffset = Math.max(0, bytes.length - (EOCD_MIN_BYTES + MAX_COMMENT_BYTES) - paddingLimit);
  let padded: number | undefined;
  for (let at = bytes.length - EOCD_MIN_BYTES; at >= minOffset; at--) {
    if (bytes.readUInt32LE(at) !== EOCD_SIGNATURE) continue;
    const end = at + EOCD_MIN_BYTES + bytes.readUInt16LE(at + 20);
    if (end === bytes.length) return { ok: true, offset: at };
    if (!paddingLimit || end > bytes.length || bytes.length - end > paddingLimit) continue;
    let allZero = true;
    for (let cursor = end; cursor < bytes.length; cursor++) {
      if (bytes[cursor] !== 0) {
        allZero = false;
        break;
      }
    }
    if (!allZero) continue;
    if (at !== bytes.readUInt32LE(at + 16) + bytes.readUInt32LE(at + 12)) continue;
    if (padded !== undefined) return { ok: false, reason: 'ambiguous' };
    padded = at;
  }
  return padded !== undefined ? { ok: true, offset: padded } : { ok: false, reason: 'missing' };
}
