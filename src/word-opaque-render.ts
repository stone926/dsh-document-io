import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { DocumentError } from './errors.js';

const TRIM_PAD_PX = 16;
const WHITE = { r: 255, g: 255, b: 255, alpha: 1 };

export function buildIsolatedDrawingDocx(packageBytes: Buffer, drawingXml: string, maxBytes: number): Buffer {
  const entries = unzipSync(new Uint8Array(packageBytes.buffer, packageBytes.byteOffset, packageBytes.byteLength));
  const documentEntry = entries['word/document.xml'];
  if (!documentEntry) {
    throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', 'Source Word package has no word/document.xml for drawing rendering.', { stage: 'render', reason: 'word-drawing-source-missing' });
  }
  const documentXml = strFromU8(documentEntry);
  const bodyOpen = /<((?:[A-Za-z_][\w.-]*:)?)body\b[^>]*>/u.exec(documentXml);
  const wordPrefix = bodyOpen?.[1] ?? '';
  const bodyCloseTag = `</${wordPrefix}body>`;
  const bodyClose = bodyOpen ? documentXml.lastIndexOf(bodyCloseTag) : -1;
  if (!bodyOpen || bodyClose < 0) {
    throw new DocumentError('DOCUMENT_RESOURCE_UNAVAILABLE', 'Source word/document.xml has no valid body wrapper for drawing rendering.', { stage: 'render', reason: 'word-drawing-source-invalid' });
  }
  const prefix = documentXml.slice(0, bodyOpen.index + bodyOpen[0].length);
  const suffix = documentXml.slice(bodyClose);
  const bodyContent = documentXml.slice(bodyOpen.index + bodyOpen[0].length, bodyClose);
  const escapedPrefix = wordPrefix.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
  const sectMatch = new RegExp(`<${escapedPrefix}sectPr\\b[\\s\\S]*<\\/${escapedPrefix}sectPr>`, 'u').exec(bodyContent);
  const refPattern = new RegExp(`<${escapedPrefix}(?:header|footer)Reference\\b[^>]*\\/>`, 'gu');
  const sectPr = (sectMatch ? sectMatch[0] : '').replace(refPattern, '');
  const isolatedXml = `${prefix}<${wordPrefix}p><${wordPrefix}r>${drawingXml}</${wordPrefix}r></${wordPrefix}p>${sectPr}${suffix}`;
  entries['word/document.xml'] = strToU8(isolatedXml);
  const output = Buffer.from(zipSync(entries));
  if (output.length > maxBytes) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'Isolated Word drawing package exceeds the conversion byte budget.', { stage: 'render', reason: 'word-drawing-too-large' });
  }
  return output;
}

export function pngDimensions(png: Buffer): { width: number; height: number } {
  if (png.length >= 24 && png.readUInt32BE(0) === 0x89504e47 && png.readUInt32BE(12) === 0x49484452) {
    const width = png.readUInt32BE(16);
    const height = png.readUInt32BE(20);
    if (width > 0 && height > 0) return { width, height };
  }
  return { width: 1, height: 1 };
}

export async function trimRenderedDrawingPng(png: Buffer): Promise<{ image: Buffer; width: number; height: number }> {
  try {
    const { default: sharp } = await import('sharp');
    const trimmed = await sharp(png)
      .trim({ background: '#ffffff', threshold: 4 })
      .extend({ top: TRIM_PAD_PX, bottom: TRIM_PAD_PX, left: TRIM_PAD_PX, right: TRIM_PAD_PX, background: WHITE })
      .png()
      .toBuffer({ resolveWithObject: true });
    if (trimmed.info.width > 0 && trimmed.info.height > 0) {
      return { image: trimmed.data, width: trimmed.info.width, height: trimmed.info.height };
    }
  } catch {
  }
  const dims = pngDimensions(png);
  return { image: png, width: dims.width, height: dims.height };
}
