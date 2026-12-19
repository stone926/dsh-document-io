export interface MediaPart {
  sha256?: string;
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
  '.wmv': 'video/x-ms-wmv',
  '.wma': 'audio/x-ms-wma',
  '.avi': 'video/x-msvideo',
  '.mov': 'video/quicktime',
  '.m4v': 'video/mp4',
  '.flac': 'audio/flac',
  '.aac': 'audio/aac',
});

const asfHeader = '3026b2758e66cf11a6d900aa0062ce6c';

export function matchesMediaContainer(bytes: Uint8Array, extension: string): boolean | undefined {
  const data = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (extension === 'mp3') {
    let start = 0;
    if (data.length >= 10 && data.toString('ascii', 0, 3) === 'ID3') {
      if (data[3]! < 2 || data[3]! > 4 || data.subarray(6, 10).some(value => value & 0x80)) return;
      start = 10 + (data[6]! << 21 | data[7]! << 14 | data[8]! << 7 | data[9]!);
      if (start >= data.length) return;
    }
    for (let at = start; at + 4 <= Math.min(data.length, start + 65_536); at++) {
      if (data[at] === 0xff && (data[at + 1]! & 0xe0) === 0xe0 && (data[at + 1]! & 0x18) !== 0x08
          && (data[at + 1]! & 6) === 2 && (data[at + 2]! & 0xf0) !== 0xf0 && (data[at + 2]! & 0x0c) !== 0x0c) return true;
    }
    return;
  }
  if (['mp4', 'm4a', 'm4v', 'mov'].includes(extension)) {
    let at = 0;
    for (let boxes = 0; boxes < 16 && at + 8 <= Math.min(data.length, 65_536); boxes++) {
      const size = data.readUInt32BE(at), name = data.toString('ascii', at + 4, at + 8);
      if (size < 8 || at + size > data.length) return;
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
      && data.readBigUInt64LE(16) >= 30n && data.readBigUInt64LE(16) <= BigInt(data.length);
  }
  if (extension === 'avi') return data.length >= 12 && data.toString('latin1', 0, 4) === 'RIFF'
    && data.toString('latin1', 8, 12) === 'AVI ' && data.readUInt32LE(4) + 8 <= data.length;
  if (extension === 'flac') return data.length >= 42 && data.toString('latin1', 0, 4) === 'fLaC'
    && (data[4]! & 0x7f) === 0 && data.readUIntBE(5, 3) === 34;
  if (extension === 'aac') return data.length > 7 && data[0] === 0xff && (data[1]! & 0xf6) === 0xf0
    && (data[2]! & 0x3c) !== 0x3c && ((data[3]! & 3) << 11 | data[4]! << 3 | data[5]! >> 5) <= data.length;
  if (extension === 'wav') return data.length >= 12 && data.toString('ascii', 0, 4) === 'RIFF' && data.toString('ascii', 8, 12) === 'WAVE' && data.readUInt32LE(4) + 8 <= data.length ? true : undefined;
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
