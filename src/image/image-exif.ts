export function exifOrientation(data: Buffer): number | undefined {
  const tiff = data.toString('latin1', 0, 6) === 'Exif\0\0' ? data.subarray(6) : data;
  if (tiff.length < 8) return;
  const order = tiff.readUInt16BE(0);
  if (order !== 0x4949 && order !== 0x4d4d) return;
  const littleEndian = order === 0x4949;
  const u16 = (at: number) => littleEndian ? tiff.readUInt16LE(at) : tiff.readUInt16BE(at);
  const u32 = (at: number) => littleEndian ? tiff.readUInt32LE(at) : tiff.readUInt32BE(at);
  if (u16(2) !== 42) return;
  const directory = u32(4);
  if (directory < 8 || directory + 2 > tiff.length) return;
  const end = directory + 2 + u16(directory) * 12;
  if (end + 4 > tiff.length) return;
  for (let entry = directory + 2; entry < end; entry += 12) {
    if (u16(entry) !== 0x0112 || u16(entry + 2) !== 3 || u32(entry + 4) !== 1) continue;
    const orientation = u16(entry + 8);
    if (orientation >= 1 && orientation <= 8) return orientation;
  }
}
