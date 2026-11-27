type Channel = { shift: number; range: number };
interface Bitmap {
  width: number; height: number; topDown: boolean; bits: number; compression: number;
  offset: number; end: number; stride: number; palette: Buffer; paletteStride: number;
  channels: Channel[]; dpi?: [number, number];
}

function invalid(): never { throw new Error('Bitmap header or pixel data is invalid or unsupported.'); }

function channel(mask: number, bits: number): Channel {
  if (!mask) return { shift: 0, range: 0 };
  const shift = 31 - Math.clz32(mask & -mask);
  const range = mask >>> shift;
  if ((range & (range + 1)) || (bits < 32 && mask >= 2 ** bits)) invalid();
  return { shift, range };
}

export function inspectBitmap(data: Buffer): Bitmap {
  if (data.length < 26 || data.readUInt16LE(0) !== 0x4d42) return invalid();
  const end = data.readUInt32LE(2), offset = data.readUInt32LE(10), header = data.readUInt32LE(14);
  if (end > data.length || end < offset || offset < 14 + header || ![12, 40, 52, 56, 64, 108, 124].includes(header)) return invalid();
  const core = header === 12, os2 = header === 64;
  const width = core ? data.readUInt16LE(18) : data.readInt32LE(18);
  const signedHeight = core ? data.readUInt16LE(20) : data.readInt32LE(22);
  const height = Math.abs(signedHeight), topDown = signedHeight < 0;
  const planes = data.readUInt16LE(core ? 22 : 26), bits = data.readUInt16LE(core ? 24 : 28);
  const compression = core ? 0 : data.readUInt32LE(30);
  const rle = compression === 1 && bits === 8 || compression === 2 && bits === 4;
  const bitfields = !os2 && (compression === 3 || compression === 6) && (bits === 16 || bits === 32);
  if (width < 1 || height < 1 || planes !== 1 || ![1, 4, 8, 16, 24, 32].includes(bits) ||
    compression !== 0 && !bitfields && !rle || topDown && (core || os2 || rle)) return invalid();
  const stride = Math.ceil(width * bits / 32) * 4;
  if (!rle && stride > Math.floor((end - offset) / height)) return invalid();
  let paletteAt = 14 + header;
  const masks = bits === 16 ? [0x7c00, 0x03e0, 0x001f, 0] : [0xff0000, 0xff00, 0xff, 0];
  if (bitfields) {
    const maskCount = compression === 6 || header >= 56 ? 4 : 3;
    if (header < 40 + maskCount * 4 && header !== 40 || 54 + maskCount * 4 > offset) return invalid();
    if (header === 40) paletteAt += maskCount * 4;
    for (let index = 0; index < maskCount; index++) masks[index] = data.readUInt32LE(54 + index * 4);
    if (!masks[0] || !masks[1] || !masks[2] || compression === 6 && !masks[3]) return invalid();
    let used = 0;
    for (const mask of masks) {
      if (used & mask) return invalid();
      used |= mask;
    }
  }
  const channels = masks.map(mask => channel(mask, bits === 16 ? 16 : 32));
  const paletteStride = core ? 3 : 4;
  const colors = bits > 8 ? 0 : (core ? 0 : data.readUInt32LE(46)) || 2 ** bits;
  if (colors > 2 ** bits || paletteAt + colors * paletteStride > offset) return invalid();
  const palette = data.subarray(paletteAt, paletteAt + colors * paletteStride);
  const x = core ? 0 : data.readInt32LE(38), y = core ? 0 : data.readInt32LE(42);
  return { width, height, topDown, bits, compression, offset, end, stride, palette, paletteStride, channels,
    ...(x > 0 && y > 0 && { dpi: [x * 0.0254, y * 0.0254] }) };
}

function palettePixel(output: Buffer, at: number, color: number, bitmap: Bitmap) {
  const entry = color * bitmap.paletteStride, { palette } = bitmap;
  if (entry >= palette.length) invalid();
  output[at] = palette[entry + 2]!;
  output[at + 1] = palette[entry + 1]!;
  output[at + 2] = palette[entry]!;
  output[at + 3] = 255;
}

function decodeRle(data: Buffer, bitmap: Bitmap, output: Buffer) {
  const { width, height, offset, end, bits, palette } = bitmap;
  const first = [palette[2]!, palette[1]!, palette[0]!, 255];
  output.fill(Buffer.from(first));
  let at = offset, x = 0, y = 0;
  const put = (value: number, index: number) => palettePixel(output, ((height - y - 1) * width + x++) * 4,
    bits === 8 ? value : index % 2 ? value & 15 : value >>> 4, bitmap);
  while (at + 2 <= end) {
    const count = data[at++]!, value = data[at++]!;
    if (count) {
      if (y >= height || count > width - x) return invalid();
      for (let index = 0; index < count; index++) put(value, index);
    } else if (value === 0) {
      if (y >= height) return invalid();
      x = 0;
      y++;
    } else if (value === 1) return;
    else if (value === 2) {
      if (at + 2 > end) return invalid();
      x += data[at++]!;
      y += data[at++]!;
      if (x >= width || y >= height) return invalid();
    } else {
      const bytes = bits === 8 ? value : Math.ceil(value / 2), padded = bytes + bytes % 2;
      if (at + padded > end || y >= height || value > width - x) return invalid();
      for (let index = 0; index < value; index++) put(data[at + (bits === 8 ? index : index >>> 1)]!, index);
      at += padded;
    }
  }
  invalid();
}

export function decodeBitmap(data: Buffer, maxImagePixels: number): { pixels: Buffer; width: number; height: number } {
  const bitmap = inspectBitmap(data), { width, height, bits, topDown, offset, stride, channels } = bitmap;
  if (width > Math.floor(maxImagePixels / height)) return invalid();
  const pixels = Buffer.allocUnsafe(width * height * 4);
  if (bitmap.compression === 1 || bitmap.compression === 2) {
    decodeRle(data, bitmap, pixels);
    return { pixels, width, height };
  }
  const masks = channels.map(({ shift, range }) => range << shift);
  const indexed = bits <= 8;
  for (let y = 0, at = 0; y < height; y++) {
    const row = offset + stride * (topDown ? y : height - y - 1);
    for (let x = 0; x < width; x++, at += 4) {
      if (indexed) {
        const bit = x * bits, color = data[row + (bit >>> 3)]! >>> (8 - bits - bit % 8) & (2 ** bits - 1);
        palettePixel(pixels, at, color, bitmap);
      } else if (bits === 24) {
        pixels[at] = data[row + x * 3 + 2]!;
        pixels[at + 1] = data[row + x * 3 + 1]!;
        pixels[at + 2] = data[row + x * 3]!;
        pixels[at + 3] = 255;
      } else {
        const color = bits === 16 ? data.readUInt16LE(row + x * 2) : data.readUInt32LE(row + x * 4);
        for (let index = 0; index < 4; index++) {
          const { shift, range } = channels[index]!;
          pixels[at + index] = range ? Math.round(((color & masks[index]!) >>> shift) * 255 / range) : 255;
        }
      }
    }
  }
  return { pixels, width, height };
}
