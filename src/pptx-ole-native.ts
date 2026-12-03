import { hasCfbSignature, type CfbFile } from './cfb-file.js';
import { hasZipSignature } from './xlsx-zip.js';

const MAX_NAME_BYTES = 4096;
export type OlePackageWrapper = 'ole10native' | 'package-stream';

export function ole10NativePayload(stream: Buffer): Buffer | undefined {
  if (stream.length < 8 || stream.readUInt32LE(0) !== stream.length - 4) return;
  const native = stream.subarray(4);
  if (hasZipSignature(native) || hasCfbSignature(native)) return native;
  if (native.readUInt16LE(0) !== 2) return native;
  const compact = native.subarray(2);
  if (hasZipSignature(compact) || hasCfbSignature(compact)) return compact;

  let offset = 2;
  for (let field = 0; field < 2; field++) {
    const end = native.subarray(offset, offset + MAX_NAME_BYTES).indexOf(0);
    if (end <= 0) return;
    offset += end + 1;
  }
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
  const payload = native.subarray(start, offset);
  if (offset === native.length || offset + 2 === native.length && native.readUInt16LE(offset) === 0) return payload;
  for (let field = 0; field < 3; field++) {
    if (offset + 4 > native.length) return;
    const units = native.readUInt32LE(offset);
    if (units * 2 > MAX_NAME_BYTES) return;
    offset += 4 + units * 2;
  }
  if (offset === native.length) return payload;
}

export function compoundPackagePayload(file: CfbFile): { data: Buffer; wrapper: OlePackageWrapper } | undefined {
  const pack = file.stream('Package'), native = file.stream('\x01Ole10Native');
  const packaged = pack?.size ? pack.read(0, pack.size) : undefined;
  const nativeData = native?.size ? ole10NativePayload(native.read(0, native.size)) : undefined;
  if (packaged && nativeData && !packaged.equals(nativeData)) return;
  if (packaged) return { data: packaged, wrapper: 'package-stream' };
  if (nativeData) return { data: nativeData, wrapper: 'ole10native' };
}
