import { createHash } from 'node:crypto';
import type { Ptr } from '@embedpdf/engine-runtime';
import { decodePdfFontNameBytes } from '../font/font-charset.js';
import { inspectFontBuffer } from '../font/font-sfnt.js';
import { pdfCffProgramFormat } from './pdf-native-cff.js';
import type { PdfiumRuntime } from './pdfium-engine-runtime.js';
import { symbolFontTable } from '../font/symbol-maps.js';

export type PdfiumFontEvidence = { sourceFont: string; baseFont: string } & (
  { embedded: false } | { embedded: true; embeddedFontName: string; embeddedFontSha256: string; embeddedFontFormat?: 'cff' }
);

const MAX_FONT_NAME_BYTES = 4096;
const PDFIUM_TYPE1_FONT = 1;
export const PDFIUM_MAX_EMBEDDED_FONT_BYTES = 4 * 1024 ** 2;

export const withoutPdfFontSubset = (name: string): string => name.replace(/^[A-Z]{6}\+/, '');

export function pdfiumFontNamesMatch(runtimeName: string, declaredName: string): boolean {
  const strip = (name: string) => withoutPdfFontSubset(name)
    .replace(/-(?:Identity-[HV]|Uni[A-Za-z0-9_-]+|ETen[A-Za-z0-9_-]*|GB[A-Za-z0-9_-]*|KSC[A-Za-z0-9_-]*|90ms-[A-Za-z0-9_-]*|H|V)$/u, '');
  return runtimeName === declaredName || strip(runtimeName) === strip(declaredName);
}

export function pdfiumEmbeddedFontSha256(runtime: PdfiumRuntime, font: Ptr): string | undefined {
  if (runtime.api.FPDFFont_GetIsEmbedded(font) !== 1) return;
  return withPdfiumFontBytes(runtime, font, (pointer, size) =>
    createHash('sha256').update(runtime.mem.readBytes(pointer, size)).digest('hex'));
}

export function pdfiumUsesCffProgram(runtime: PdfiumRuntime, font: Ptr): boolean {
  if (runtime.api.FPDFFont_GetIsEmbedded(font) !== 1) return false;
  return withPdfiumFontBytes(runtime, font, (pointer, size) =>
    pdfCffProgramFormat(runtime.mem.readBytes(pointer, Math.min(size, 4))) !== undefined) === true;
}

function withPdfiumFontBytes<T>(runtime: PdfiumRuntime, font: Ptr,
  read: (pointer: Ptr, size: number) => T | undefined, external = false): T | undefined {
  const sizePointer = runtime.alloc(8);
  try {
    if (!runtime.fontSizes.data(font, runtime.nullPointer, 0, sizePointer)) return;
    const size = runtime.readSize(sizePointer);
    if (size <= 0) return;
    if (external) return read(runtime.nullPointer, size);
    if (size > PDFIUM_MAX_EMBEDDED_FONT_BYTES) return;
    const pointer = runtime.alloc(size);
    try {
      if (runtime.fontSizes.data(font, pointer, size, sizePointer) && runtime.readSize(sizePointer) === size) return read(pointer, size);
    } finally {
      runtime.free(pointer);
    }
  } finally {
    runtime.free(sizePointer);
  }
}

function declaredEncoding(name: string | undefined) {
  return name ? symbolFontTable(withoutPdfFontSubset(name)) : undefined;
}

function pdfiumName(runtime: PdfiumRuntime, read: (pointer: Ptr, size: number) => number): string | undefined {
  const size = Number(read(runtime.nullPointer, 0));
  if (size < 2 || size > MAX_FONT_NAME_BYTES) return;
  const pointer = runtime.alloc(size);
  try {
    if (Number(read(pointer, size)) !== size) return;
    const data = runtime.mem.readBytes(pointer, size);
    if (data.indexOf(0) !== size - 1) return;
    return decodePdfFontNameBytes(Buffer.from(data.subarray(0, size - 1)));
  } finally {
    runtime.free(pointer);
  }
}

export function pdfiumBaseFont(runtime: PdfiumRuntime, font: Ptr) {
  return pdfiumName(runtime, (pointer, size) => runtime.fontSizes.baseName(font, pointer, size));
}

function embeddedTrueTypeName(runtime: PdfiumRuntime, pointer: Ptr, size: number, encoding: ReturnType<typeof declaredEncoding>): string | undefined {
  if (!encoding) return;
  try {
    const faces = inspectFontBuffer(Buffer.from(runtime.mem.readBytes(pointer, size)));
    if (faces.length !== 1) return;
    const face = faces[0]!;
    const psName = face.postScriptNames.find(name => declaredEncoding(name) === encoding);
    const matchedName = psName ?? face.families.find(name => declaredEncoding(name) === encoding);
    if (!matchedName) return;
    const conflictingFamily = face.families.some(name => {
      const resolved = declaredEncoding(name);
      return resolved !== undefined && resolved !== encoding;
    });
    if (!conflictingFamily) return matchedName;
  } catch {
  }
}

function embeddedPostScriptName(runtime: PdfiumRuntime, pointer: Ptr, size: number, baseFont: string): string | undefined {
  const { api } = runtime;
  const encoding = declaredEncoding(baseFont);
  if (!encoding) return;
  const document = api.FPDF_CreateNewDocument();
  if (document) {
    try {
      const inspected = api.FPDFText_LoadFont(document, pointer, size, PDFIUM_TYPE1_FONT, true);
      if (inspected) {
        try {
          if (api.FPDFFont_GetIsEmbedded(inspected) === 1) {
            const postScriptName = pdfiumBaseFont(runtime, inspected);
            if (declaredEncoding(postScriptName) === encoding) {
              const family = pdfiumName(runtime, (buffer, length) => runtime.fontSizes.familyName(inspected, buffer, length));
              const familyEncoding = declaredEncoding(family);
              if (familyEncoding === undefined || familyEncoding === encoding) return postScriptName;
            }
          }
        } finally {
          api.FPDFFont_Close(inspected);
        }
      }
    } finally {
      api.FPDF_CloseDocument(document);
    }
  }
  return embeddedTrueTypeName(runtime, pointer, size, encoding);
}

export function pdfiumFontEvidence(runtime: PdfiumRuntime, textPage: Ptr, characterIndex: number,
  font: Ptr, baseFont: string): PdfiumFontEvidence | undefined {
  const api = runtime.api;
  const sourceFont = pdfiumName(runtime, (pointer, size) => api.FPDFText_GetFontInfo(textPage, characterIndex,
    pointer, size, runtime.nullPointer));
  const embedded = api.FPDFFont_GetIsEmbedded(font);
  if (!sourceFont || withoutPdfFontSubset(sourceFont) !== withoutPdfFontSubset(baseFont) || (embedded !== 0 && embedded !== 1)) return;
  if (!declaredEncoding(baseFont)) return;
  return withPdfiumFontBytes<PdfiumFontEvidence>(runtime, font, (pointer, size) => {
    if (!embedded) return { sourceFont, baseFont, embedded: false };
    const embeddedFontName = embeddedPostScriptName(runtime, pointer, size, baseFont);
    if (embeddedFontName) {
      const bytes = runtime.mem.readBytes(pointer, size);
      return { sourceFont, baseFont, embedded: true, embeddedFontName,
        embeddedFontSha256: createHash('sha256').update(bytes).digest('hex'),
        ...(pdfCffProgramFormat(bytes) && { embeddedFontFormat: 'cff' }) };
    }
  }, !embedded);
}
