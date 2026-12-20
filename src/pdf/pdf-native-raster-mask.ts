import { PDFArray, PDFNumber, PDFRawStream } from './pdf-native-declaration-library.js';
import { decodedDeclarationStream, pdfInteger, pdfName, preservePdfSourceFailure, readObject, resolveObject } from './pdf-native-declaration-objects.js';

import type { PdfiumBox } from './pdfium-engine.js';

const maxPaintBytes = 64 * 1024;
const maxMaskBytes = 4 * 1024 ** 2;
const maxPageBytes = 12 * 1024 ** 2;

export interface PdfRasterMask {
  alphaBox: PdfiumBox;
  maskPixels: [number, number];
}

function size(image: PDFRawStream, name: string): number {
  const value = pdfInteger(resolveObject(image.dict, name));
  return value && value > 0 && value <= 32768 ? value : 0;
}

function paintComponents(image: PDFRawStream, width: number, height: number): number {
  const color = resolveObject(image.dict, 'ColorSpace'), bits = size(image, 'BitsPerComponent');
  const name = pdfName(color);
  if (bits === 8 && (name === 'DeviceRGB' || name === 'DeviceGray')) {
    return name === 'DeviceRGB' ? 3 : 1;
  }
  if (bits === 1 && width <= 4 && height <= 4 && color instanceof PDFArray && color.size() === 4
    && pdfName(color.lookup(0)) === 'Indexed' && pdfName(color.lookup(1)) === 'DeviceRGB' && pdfInteger(color.lookup(2)) === 1) {
    return 0;
  }
  return -1;
}

function uniformSamples(bytes: Uint8Array, components: number, width: number): boolean {
  if (components) return bytes.every((sample, index) => sample === bytes[index % components]);
  const used = 0xff << (8 - width) & 0xff;
  const first = bytes[0]! & used;
  return (first === 0 || first === used) && bytes.every(sample => (sample & used) === first);
}

function alphaBox(bytes: Uint8Array, width: number, height: number, bits: number): PdfiumBox | undefined {
  let left = width, right = 0, top = height, bottom = 0, transparent = false;
  const stride = Math.ceil(width * bits / 8), last = stride - 1;
  const finalBits = 0xff << ((8 - width % 8) % 8) & 0xff;
  for (let y = 0; y < height; y++) {
    for (let i = 0; i < stride; i++) {
      let value = bytes[y * stride + i]!;
      if (bits === 1) {
        const used = i === last ? finalBits : 0xff;
        value &= used;
        transparent ||= value !== used;
      } else transparent ||= value === 0;
      if (!value) continue;
      top = Math.min(top, y);
      bottom = y + 1;
      left = Math.min(left, bits === 1 ? 8 * i + Math.clz32(value) - 24 : i);
      right = Math.max(right, bits === 1 ? 8 * i + Math.clz32((value & -value) >>> 0) - 23 : i + 1);
    }
  }
  if (transparent && left < right && top < bottom) return [left / width, top / height, right / width, bottom / height];
}

function grayMask(image: PDFRawStream) {
  const mask = resolveObject(image.dict, 'SMask');
  if (!(mask instanceof PDFRawStream) || pdfName(resolveObject(mask.dict, 'Subtype')) !== 'Image'
    || pdfName(resolveObject(mask.dict, 'ColorSpace')) !== 'DeviceGray') return;
  if (!readObject(mask.dict, 'Decode')) return mask;
  const decode = resolveObject(mask.dict, 'Decode');
  if (decode instanceof PDFArray && decode.size() === 2 && pdfInteger(decode.lookup(0)) === 0 && pdfInteger(decode.lookup(1)) === 1) return mask;
}

type Matte = readonly [number, number, number];

function matteColor(image: PDFRawStream, mask: PDFRawStream, width: number, height: number): Matte | undefined {
  const matte = resolveObject(mask.dict, 'Matte'), components = paintComponents(image, width, height);
  if (!(matte instanceof PDFArray) || components < 1 || matte.size() !== components || readObject(image.dict, 'Decode')) return;
  const channel: number[] = [];
  for (let i = 0; i < components; i++) {
    const item = matte.lookup(i);
    if (!(item instanceof PDFNumber)) return;
    const value = item.asNumber();
    if (!Number.isFinite(value) || value < 0 || value > 1) return;
    channel.push(value * 255);
  }
  return [channel[0]!, channel[1] ?? channel[0]!, channel[2] ?? channel[0]!];
}

// ISO 32000-1 section 11.5.2. Undo the per-component matte blend in the
// parent color space before storing straight RGBA for PNG.
export function undoMatte(rgba: Uint8Array, matte: Matte) {
  for (let i = 0; i < rgba.length; i += 4) {
    const alpha = rgba[i + 3]!;
    if (alpha === 255) continue;
    for (let k = 0; k < 3; k++) {
      const m = matte[k]!;
      const c = alpha ? m + (rgba[i + k]! - m) * 255 / alpha : 0;
      rgba[i + k] = Math.max(0, Math.min(255, Math.round(c)));
    }
  }
}

// The original bitmap API skips a separate soft mask. Reattach its
// samples only when one source stream matches the complete pixel grid.
export function imageOpacity(images: Set<PDFRawStream>, raw: Uint8Array, width: number, height: number) {
  let matched: PDFRawStream | undefined;
  const source = Buffer.from(raw.buffer, raw.byteOffset, raw.byteLength);
  for (const image of images) {
    if (size(image, 'Width') !== width || size(image, 'Height') !== height || !source.equals(image.getContents())) continue;
    if (matched) return;
    matched = image;
  }
  if (!matched || readObject(matched.dict, 'Mask') || readObject(matched.dict, 'ImageMask')) return;
  const mask = grayMask(matched);
  if (!mask || readObject(mask.dict, 'ImageMask') || readObject(mask.dict, 'SMask') || readObject(mask.dict, 'Mask')
    || size(mask, 'Width') !== width || size(mask, 'Height') !== height || mask.getContents().length > maxMaskBytes) return;
  const matte = matteColor(matched, mask, width, height);
  if (!matte && readObject(mask.dict, 'Matte')) return;
  const bits = size(mask, 'BitsPerComponent'), stride = Math.ceil(width * bits / 8);
  if ((bits !== 8 && bits !== 1) || stride * height > maxMaskBytes) return;
  const samples = decodedDeclarationStream(mask, stride * height);
  if (samples.length !== stride * height) return;
  if (bits === 8) return { samples, matte };
  const pixels = new Uint8Array(width * height);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) pixels[y * width + x] = samples[y * stride + (x >> 3)]! & (128 >> (x & 7)) ? 255 : 0;
  }
  return { samples: pixels, matte };
}

export class PdfRasterMasks {
  private readonly cache = new WeakMap<PDFRawStream, PdfRasterMask | null>();
  private remaining = maxPageBytes;

  read(image: PDFRawStream): PdfRasterMask | undefined {
    if (!readObject(image.dict, 'SMask')) return;
    if (this.cache.has(image)) return this.cache.get(image) ?? undefined;
    let result: PdfRasterMask | undefined;
    try { result = this.decode(image); }
    catch (error) { preservePdfSourceFailure(error); }
    this.cache.set(image, result ?? null);
    return result;
  }

  private decode(image: PDFRawStream): PdfRasterMask | undefined {
    const width = size(image, 'Width'), height = size(image, 'Height');
    if (!width || !height || readObject(image.dict, 'Decode') || readObject(image.dict, 'Mask')) return;
    const mask = grayMask(image);
    if (!mask) return;
    const components = paintComponents(image, width, height);
    if (components < 0) return;
    const paintBytes = (components ? width * components : 1) * height;
    const mw = size(mask, 'Width'), mh = size(mask, 'Height'), bits = size(mask, 'BitsPerComponent');
    if (!mw || !mh || (bits !== 1 && bits !== 8)) return;
    const maskBytes = Math.ceil(mw * bits / 8) * mh;
    const total = paintBytes + maskBytes;
    if (paintBytes > maxPaintBytes || maskBytes > maxMaskBytes || total > this.remaining
      || image.getContents().length > maxPaintBytes || mask.getContents().length > maxMaskBytes) return;
    this.remaining -= total;
    const paint = decodedDeclarationStream(image, paintBytes);
    if (paint.length !== paintBytes || !uniformSamples(paint, components, width)) return;
    const alpha = decodedDeclarationStream(mask, maskBytes);
    if (alpha.length !== maskBytes) return;
    const bounds = alphaBox(alpha, mw, mh, bits);
    if (bounds) return { alphaBox: bounds, maskPixels: [mw, mh] };
  }
}
