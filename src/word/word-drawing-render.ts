import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { DocumentError } from '../errors.js';

const TRIM_PAD_PX = 16;
const WHITE = { r: 255, g: 255, b: 255, alpha: 1 };

function normalizeTopLevelVmlStyle(style: string): string {
  return style
    .replace(/(^|;)\s*(?:margin-left|margin-top|left|top)\s*:[^;"]*/giu, '$1')
    .replace(/;{2,}/gu, ';')
    .replace(/^;|;$/gu, '');
}

export function normalizeDrawingForIsolatedCanvas(drawingXml: string): string {
  let normalized = drawingXml
    .replace(/<((?:[A-Za-z_][\w.-]*:)?)positionH\b[^>]*>[\s\S]*?<\/\1positionH>/gu,
      '<$1positionH relativeFrom="margin"><$1posOffset>0</$1posOffset></$1positionH>')
    .replace(/<((?:[A-Za-z_][\w.-]*:)?)positionV\b[^>]*>[\s\S]*?<\/\1positionV>/gu,
      '<$1positionV relativeFrom="margin"><$1posOffset>0</$1posOffset></$1positionV>');
  if (/<(?:[A-Za-z_][\w.-]*:)?pict\b/u.test(normalized)) {
    let replacedTopVml = false;
    normalized = normalized.replace(
      /(<(?:[A-Za-z_][\w.-]*:)?(?:group|shape|rect|oval|line|polyline|arc|curve|roundrect)\b[^>]*?\bstyle=")([^"]*)(")/iu,
      (full, before: string, style: string, after: string) => {
        if (replacedTopVml) return full;
        replacedTopVml = true;
        return `${before}${normalizeTopLevelVmlStyle(style)}${after}`;
      },
    );
  }
  return normalized;
}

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
  const normalizedDrawing = normalizeDrawingForIsolatedCanvas(drawingXml);
  const isolatedXml = `${prefix}<${wordPrefix}p><${wordPrefix}r>${normalizedDrawing}</${wordPrefix}r></${wordPrefix}p>${sectPr}${suffix}`;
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
