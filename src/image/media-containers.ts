export interface MediaPart {
  sha256?: string;
  soundRecord?: { offset: number; id: number };
  unavailable?: 'invalid container' | 'byte limit exceeded';
  part: string;
  bytes: number;
  extension: string;
  kind: 'audio' | 'video';
}

export const mediaContentTypes: Readonly<Record<string, string>> = Object.freeze({
  '.mp3': 'audio/mpeg',
  '.mp4': 'video/mp4',
  '.m4a': 'audio/mp4',
  '.ogg': 'audio/ogg',
  '.ogv': 'video/ogg',
  '.webm': 'video/webm',
  '.wav': 'audio/wav',
  '.aiff': 'audio/aiff',
  '.aif': 'audio/aiff',
  '.aifc': 'audio/aiff',
  '.wmv': 'video/x-ms-wmv',
  '.wma': 'audio/x-ms-wma',
  '.avi': 'video/x-msvideo',
  '.mov': 'video/quicktime',
  '.m4v': 'video/mp4',
  '.flac': 'audio/flac',
  '.aac': 'audio/aac',
});

const asfHeader = '3026b2758e66cf11a6d900aa0062ce6c';

function audioFrameStart(data: Buffer): number {
  if (data.length < 10 || data.toString('ascii', 0, 3) !== 'ID3') return 0;
  if (data[3]! < 2 || data[3]! > 4 || data.subarray(6, 10).some(value => value & 0x80)) return -1;
  return 10 + (data[6]! << 21 | data[7]! << 14 | data[8]! << 7 | data[9]!);
}

function hasAudioFrame(data: Buffer, start: number) {
  if (start < 0 || start >= data.length) return;
  for (let at = start; at + 4 <= Math.min(data.length, start + 65_536); at++) {
    if (data[at] === 0xff && (data[at + 1]! & 0xe0) === 0xe0 && (data[at + 1]! & 0x18) !== 0x08
        && (data[at + 1]! & 6) === 2 && (data[at + 2]! & 0xf0) !== 0xf0 && (data[at + 2]! & 0x0c) !== 0x0c) return true;
  }
  return;
}

export function matchesMediaContainer(bytes: Uint8Array, extension: string, total = bytes.byteLength): boolean | undefined {
  const data = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (extension === 'mp3') {
    const start = audioFrameStart(data);
    return hasAudioFrame(data, start);
  }
  if (['mp4', 'm4a', 'm4v', 'mov'].includes(extension)) {
    let at = 0;
    for (let boxes = 0; boxes < 16 && at + 8 <= Math.min(data.length, 65_536); boxes++) {
      const size = data.readUInt32BE(at), name = data.toString('ascii', at + 4, at + 8);
      if (size < 8 || at + size > total) return;
      if (name === 'ftyp') {
        if (size < 16 || (size - 16) % 4) return;
        const supported = (brand: string) => extension === 'mov' && brand === 'qt  ' || /^(?:isom|iso[2-9]|mp4[12]|avc1|dash|M4[ABVP] |MSNV)$/.test(brand);
        if (supported(data.toString('ascii', at + 8, at + 12))) return true;
        for (let i = at + 16; i + 4 <= Math.min(at + size, at + 4096); i += 4) if (supported(data.toString('ascii', i, i + 4))) return true;
        return;
      }
      at += size;
    }
    return;
  }
  if (extension === 'wmv' || extension === 'wma') {
    return data.length >= 30 && data.toString('hex', 0, 16) === asfHeader
      && data.readBigUInt64LE(16) >= 30n && data.readBigUInt64LE(16) <= BigInt(total);
  }
  if (extension === 'avi') return data.length >= 12 && data.toString('latin1', 0, 4) === 'RIFF'
    && data.toString('latin1', 8, 12) === 'AVI ' && data.readUInt32LE(4) + 8 <= total;
  if (extension === 'flac') return data.length >= 42 && data.toString('latin1', 0, 4) === 'fLaC'
    && (data[4]! & 0x7f) === 0 && data.readUIntBE(5, 3) === 34;
  if (extension === 'aac') return data.length > 7 && data[0] === 0xff && (data[1]! & 0xf6) === 0xf0
    && (data[2]! & 0x3c) !== 0x3c && ((data[3]! & 3) << 11 | data[4]! << 3 | data[5]! >> 5) <= data.length;
  if (extension === 'aiff' || extension === 'aif' || extension === 'aifc') {
    const kind = data.toString('latin1', 8, 12);
    return data.length >= 12 && data.toString('latin1', 0, 4) === 'FORM'
      && (kind === 'AIFF' || kind === 'AIFC') && data.readUInt32BE(4) + 8 <= total;
  }
  if (extension === 'wav') return data.length >= 12 && data.toString('ascii', 0, 4) === 'RIFF' && data.toString('ascii', 8, 12) === 'WAVE' && data.readUInt32LE(4) + 8 <= total ? true : undefined;
  if (extension === 'ogg' || extension === 'ogv') {
    if (data.length < 27 || data.toString('ascii', 0, 4) !== 'OggS' || data[4] !== 0 || !data[26] || 27 + data[26]! > data.length) return;
    const body = data.subarray(27, 27 + data[26]!).reduce((sum, value) => sum + value, 0);
    return body && 27 + data[26]! + body <= data.length ? true : undefined;
  }
  if (extension === 'webm') return data.length >= 8 && data.readUInt32BE(0) === 0x1a45dfa3 && data.subarray(4, Math.min(data.length, 4096)).includes(Buffer.from('webm')) ? true : undefined;
  return;
}

const extensions = Object.keys(mediaContentTypes).map(ext => ext.slice(1)).join('|');
export const mediaOriginalRoute = new RegExp('^(?:slides/([1-9]\\d*)/)?media/([1-9]\\d*)\\.(' + extensions + ')$');
export const mediaIndexRoute = /^media\/index\.txt$/u;

export function mediaPath(item: MediaPart, ordinal: number, page?: number) {
  return (page ? 'slides/' + page + '/' : '') + 'media/' + ordinal + '.' + item.extension;
}

// Container recognition needs the first page/header, not the audio or video
// payload. Synchsafe ID3 tags may precede the first audio frame by megabytes.
export async function mediaHeaderMatches(input: AsyncIterable<Buffer>, item: MediaPart): Promise<boolean> {
  const buffer = Buffer.allocUnsafe(Math.min(item.bytes, 65_536 + 4096));
  let count = 0, offset = 0, frame = item.extension === 'mp3' ? undefined : 0;
  for await (const chunk of input) {
    let start = 0;
    if (frame === undefined) {
      count += chunk.copy(buffer, count, 0, Math.min(10 - count, chunk.length));
      if (count < 10) { offset += chunk.length; continue; }
      frame = audioFrameStart(buffer.subarray(0, 10));
      if (frame < 0 || frame >= item.bytes) return false;
      if (frame) count = 0;
      else start = 10 - offset;
    }
    start = Math.max(start, frame - offset);
    if (start < chunk.length) count += chunk.copy(buffer, count, start);
    offset += chunk.length;
    if (count === buffer.length && offset < item.bytes) break;
  }
  const captured = buffer.subarray(0, count);
  return item.extension === 'mp3' ? !!hasAudioFrame(captured, 0) : !!matchesMediaContainer(captured, item.extension, item.bytes);
}
