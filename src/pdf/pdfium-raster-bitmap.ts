import type { Ptr } from '@embedpdf/engine-runtime';
import { DocumentError, MEMORY_EXHAUSTED } from '../errors.js';
import { pdfiumPageGeometry, type PdfiumDocumentHandle } from './pdfium-engine-document.js';
import { pdfRasterStage, type PdfiumRuntime } from './pdfium-engine-runtime.js';
import { nativeRasterFontWarnings } from './pdfium-raster-font-warnings.js';
import { planPdfRaster, type PdfRasterCrop } from './pdfium-raster-geometry.js';

const FPDF_ANNOT = 0x01;
const FPDF_REVERSE_BYTE_ORDER = 0x10;
const PAINT_FLAGS = FPDF_ANNOT | FPDF_REVERSE_BYTE_ORDER;
const channels = 4;

function withStaticForms<T>(document: PdfiumDocumentHandle, use: (form: Ptr) => T): T {
  const { api, nullPointer, mem, identity } = document.runtime;
  if (!api.FPDF_GetFormType(document.handle)) return use(nullPointer);
  const pointerWidth = identity.kind === 'wasm' ? 4 : 8;
  const info = Buffer.alloc(35 * pointerWidth);
  info.writeInt32LE(2, 0);
  info.writeInt32LE(1, 17 * pointerWidth);
  const pointer = document.runtime.alloc(info.byteLength, pdfRasterStage);
  try {
    mem.writeBytes(pointer, info);
    const form = api.FPDFDOC_InitFormFillEnvironment(document.handle, pointer);
    if (!form) throw new DocumentError('DOCUMENT_RENDER_FAILED', 'PDFium could not initialize static PDF form rendering.', pdfRasterStage);
    try { return use(form); } finally { api.FPDFDOC_ExitFormFillEnvironment(form); }
  } finally { document.runtime.free(pointer); }
}

function paintPage(runtime: PdfiumRuntime, document: Ptr, page: Ptr, form: Ptr, plan: ReturnType<typeof planPdfRaster>) {
  const { api } = runtime;
  const { width, height, viewport } = plan;
  const bitmap = api.FPDFBitmap_Create(width, height, 0);
  if (!bitmap) throw new DocumentError('DOCUMENT_TOO_LARGE', 'PDFium did not have enough memory for the page bitmap.', {
    ...pdfRasterStage, reason: MEMORY_EXHAUSTED, retryable: true,
  });
  try {
    if (!api.FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)) {
      throw new DocumentError('DOCUMENT_RENDER_FAILED', 'PDFium could not fill the page bitmap.', pdfRasterStage);
    }
    if (typeof api.EPDFDoc_ClearMissingCharacters === 'function') api.EPDFDoc_ClearMissingCharacters(document);
    api.FPDF_RenderPageBitmap(bitmap, page, viewport.x, viewport.y, viewport.width, viewport.height, 0, PAINT_FLAGS);
    if (form) api.FPDF_FFLDraw(form, bitmap, page, viewport.x, viewport.y, viewport.width, viewport.height, 0, PAINT_FLAGS);
    const pixels = api.FPDFBitmap_GetBuffer(bitmap);
    const stride = api.FPDFBitmap_GetStride(bitmap);
    if (!pixels || stride !== width * channels) throw new DocumentError('DOCUMENT_RENDER_FAILED', 'PDFium returned an invalid page bitmap.', pdfRasterStage);
    const copy = runtime.mem.readBytes(pixels, stride * height);
    return { pixels: Buffer.from(copy.buffer, copy.byteOffset, copy.byteLength), width, height, channels, crop: plan.crop } as const;
  } finally { api.FPDFBitmap_Destroy(bitmap); }
}

export function rasterizePdfiumPage(document: PdfiumDocumentHandle, pageNumber: number, crop: PdfRasterCrop | undefined,
  limits: Parameters<typeof planPdfRaster>[2]) {
  return withStaticForms(document, form => document.withPage(pageNumber, page => {
    const { runtime } = document;
    const { api } = runtime;
    const scratch = runtime.alloc(16, pdfRasterStage);
    try {
      const geometry = pdfiumPageGeometry(runtime, page, scratch, pageNumber, pdfRasterStage);
      const plan = planPdfRaster(geometry, crop, limits);
      if (form) api.FORM_OnAfterLoadPage(page, form);
      try {
        const bitmap = paintPage(runtime, document.handle, page, form, plan);
        return { ...bitmap, warnings: nativeRasterFontWarnings(runtime, page, document.handle) };
      }
      finally { if (form) api.FORM_OnBeforeClosePage(page, form); }
    } finally { runtime.free(scratch); }
  }));
}
