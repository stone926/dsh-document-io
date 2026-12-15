import { hasCfbSignature, type CfbFile } from '../cfb/cfb-file.js';
import { isEmbeddedOfficeFilename } from '../office/embedded-office-artifacts.js';
import { hasZipSignature } from '../xlsx/xlsx-zip.js';

const MAX_NAME_BYTES = 4096;
const UTF16 = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });
export type OlePackageWrapper = 'ole10native' | 'package-stream' | 'contents-stream';
interface NativePayload { data: Buffer; originalFilename?: string }

function originalBasename(path: string): string | undefined {
  const name = path.replace(/^[A-Z]:/i, '').split(/[\\/]/).at(-1);
  if (isEmbeddedOfficeFilename(name)) return name;
}

function unicodePath(bytes: Buffer): string | undefined {
  if (!bytes.length) return;
  try { return UTF16.decode(bytes).replace(/\0$/, ''); }
  catch { return undefined; }
}

function ole10NativePayload(stream: Buffer): NativePayload | undefined {
  if (stream.length < 8 || stream.readUInt32LE(0) !== stream.length - 4) return;
  const native = stream.subarray(4);
  if (hasZipSignature(native) || hasCfbSignature(native) || native.readUInt16LE(0) !== 2) return { data: native };
  const compact = native.subarray(2);
  if (hasZipSignature(compact) || hasCfbSignature(compact)) return { data: compact };

  let offset = 2;
  const nextString = () => {
    const end = native.subarray(offset, offset + MAX_NAME_BYTES).indexOf(0);
    if (end < 0) return;
    const value = native.subarray(offset, offset + end);
    offset += end + 1;
    return value;
  };
  const label = nextString(), path = label?.length ? nextString() : undefined;
  if (!path) return;
  offset += 4;
  if (offset + 4 > native.length) return;
  const commandSize = native.readUInt32LE(offset);
  offset += 4;
  if (!commandSize || commandSize > MAX_NAME_BYTES || commandSize > native.length - offset
    || native.subarray(offset, offset + commandSize).indexOf(0) !== commandSize - 1) return;
  offset += commandSize;
  if (offset + 4 > native.length) return;
  const size = native.readUInt32LE(offset);
  const start = offset + 4;
  offset = start + size;
  if (!size || offset > native.length) return;
  const data = native.subarray(start, offset);
  const ansi = path.every(byte => byte <= 0x7f) ? originalBasename(path.toString('ascii')) : undefined;
  if (offset === native.length || offset + 2 === native.length && native.readUInt16LE(offset) === 0) {
    return { data, ...(ansi && { originalFilename: ansi }) };
  }
  let filename: Buffer | undefined;
  for (let field = 0; field < 3; field++) {
    if (offset + 4 > native.length) return;
    const bytes = native.readUInt32LE(offset) * 2;
    offset += 4;
    if (bytes > MAX_NAME_BYTES || offset + bytes > native.length) return;
    filename = native.subarray(offset, offset + bytes);
    offset += bytes;
  }
  if (offset !== native.length) return;
  const unicode = unicodePath(filename!);
  const originalFilename = unicode ? originalBasename(unicode) : ansi;
  return { data, ...(originalFilename && { originalFilename }) };
}

export function compoundPackagePayload(file: CfbFile): (NativePayload & { wrapper: OlePackageWrapper }) | undefined {
  const pack = file.stream('Package'), native = file.stream('\x01Ole10Native');
  const packaged = pack?.size ? pack.read(0, pack.size) : undefined;
  const nativeData = native?.size ? ole10NativePayload(native.read(0, native.size)) : undefined;
  if (packaged && nativeData && !packaged.equals(nativeData.data)) return;
  const originalFilename = nativeData?.originalFilename;
  if (packaged) return { data: packaged, wrapper: 'package-stream', ...(originalFilename && { originalFilename }) };
  if (nativeData) return { ...nativeData, wrapper: 'ole10native' };
}
