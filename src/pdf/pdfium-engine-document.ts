import type { Ptr } from '@embedpdf/engine-runtime';
import { open } from 'node:fs/promises';
import { DocumentError, type DocumentErrorOptions } from '../errors.js';
import { pdfiumRuntime, type PdfiumRuntime } from './pdfium-engine-runtime.js';

export type PdfiumBox = [left: number, top: number, right: number, bottom: number];

export function isAxisAlignedRectangle(points: readonly [number, number][]): boolean {
  const [a, b, c, d, close] = points;
  if (!a || !b || !c || !d || points.length > 5 || points.some(point => !point.every(Number.isFinite))) return false;
  if (close && (close[0] !== a[0] || close[1] !== a[1])) return false;
  if (a[0] === c[0] || a[1] === c[1]) return false;
  return a[0] === b[0] && b[1] === c[1] && c[0] === d[0] && d[1] === a[1]
    || a[1] === b[1] && b[0] === c[0] && c[1] === d[1] && d[0] === a[0];
}

export interface PdfiumPageGeometry {
  width: number;
  height: number;
  rotation: number;
  box: PdfiumBox;
}

export interface PdfiumDocumentHandle {
  readonly runtime: PdfiumRuntime;
  readonly handle: Ptr;
  readonly pageCount: number;
  withPage<T>(page: number, use: (handle: Ptr) => T): T;
  close(): void;
}

const MAX_PDFIUM_INPUT = 0x7fffffff;
const PDF_HEADER = Buffer.from('%PDF-', 'ascii');

function requireSignature(bytes: Uint8Array, stage: DocumentErrorOptions) {
  if (!PDF_HEADER.equals(bytes.subarray(0, PDF_HEADER.length))) {
    throw new DocumentError('DOCUMENT_TYPE_MISMATCH', 'Document signature does not match PDF.', stage);
  }
}

export async function readPdfiumSource(source: string, maximum: number, stage: DocumentErrorOptions) {
  const handle = await open(source, 'r');
  try {
    const info = await handle.stat();
    if (!info.isFile()) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'PDF input must be a file.', stage);
    if (info.size > Math.min(maximum, MAX_PDFIUM_INPUT)) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'PDF exceeds the input byte limit.', stage);
    }
    const signature = Buffer.alloc(PDF_HEADER.length);
    await handle.read(signature, 0, signature.length, 0);
    requireSignature(signature, stage);
    const bytes = Buffer.allocUnsafe(info.size);
    let filled = 0;
    while (filled < bytes.length) {
      const { bytesRead } = await handle.read(bytes, filled, bytes.length - filled, filled);
      if (!bytesRead) throw new DocumentError('DOCUMENT_PARSE_FAILED', 'The PDF snapshot changed while it was being read.', stage);
      filled += bytesRead;
    }
    if ((await handle.stat()).size !== bytes.length || !bytes.subarray(0, signature.length).equals(signature)) {
      throw new DocumentError('DOCUMENT_PARSE_FAILED', 'The PDF snapshot changed while it was being read.', stage);
    }
    return bytes;
  } finally {
    await handle.close();
  }
}

export async function openPdfiumDocumentHandle(bytes: Uint8Array, stage: DocumentErrorOptions, password?: string): Promise<PdfiumDocumentHandle> {
  requireSignature(bytes, stage);
  if (bytes.byteLength > MAX_PDFIUM_INPUT) throw new DocumentError('DOCUMENT_TOO_LARGE', 'PDF exceeds the PDFium input limit.', stage);
  if (password?.includes('\0')) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'PDF passwords cannot contain a NUL character.', stage);
  const runtime = await pdfiumRuntime(stage);
  const { api, mem } = runtime;
  const input = runtime.alloc(bytes.byteLength, stage);
  let document = runtime.nullPointer;
  try {
    mem.writeBytes(input, bytes);
    document = api.FPDF_LoadMemDocument(input, bytes.byteLength, password ?? '');
    if (!document) {
      const pdfiumError = Number(api.FPDF_GetLastError());
      const details = { ...stage, pdfiumError };
      if (pdfiumError === 4 || pdfiumError === 5) throw new DocumentError('DOCUMENT_ENCRYPTED', 'PDF is password-protected.', details);
      throw new DocumentError('DOCUMENT_CORRUPT', 'PDF cannot be opened by PDFium.', details);
    }
    const pageCount = api.FPDF_GetPageCount(document);
    if (!Number.isSafeInteger(pageCount) || pageCount < 1) throw new DocumentError('DOCUMENT_CORRUPT', 'PDF has no physical pages.', stage);
    const requireHandle = () => {
      if (!document) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'PDFium document has already been closed.', stage);
      return document;
    };
    return {
      runtime,
      get handle() { return requireHandle(); },
      pageCount,
      withPage(number, use) {
        const handle = requireHandle();
        if (!Number.isSafeInteger(number) || number < 1 || number > pageCount) {
          throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', `Page must be from 1 to ${pageCount}.`, { ...stage, page: number });
        }
        const page = api.FPDF_LoadPage(handle, number - 1);
        if (!page) throw new DocumentError('DOCUMENT_CORRUPT', 'PDFium could not open the selected page.', { ...stage, page: number });
        try { return use(page); } finally { api.FPDF_ClosePage(page); }
      },
      close() {
        if (!document) return;
        const handle = document;
        document = runtime.nullPointer;
        try { api.FPDF_CloseDocument(handle); } finally { runtime.free(input); }
      },
    };
  } catch (error) {
    try { if (document) api.FPDF_CloseDocument(document); } finally { runtime.free(input); }
    throw error;
  }
}

export function pdfiumPageGeometry(runtime: PdfiumRuntime, page: Ptr, scratch: Ptr, number: number, stage: DocumentErrorOptions): PdfiumPageGeometry {
  const { api } = runtime;
  const details = { ...stage, page: number };
  const width = api.FPDF_GetPageWidth(page), height = api.FPDF_GetPageHeight(page);
  const rotation = api.FPDFPage_GetRotation(page) * 90;
  if (![0, 90, 180, 270].includes(rotation) || !Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
    throw new DocumentError('DOCUMENT_CORRUPT', 'PDFium returned invalid page dimensions.', details);
  }
  if (!api.FPDF_GetPageBoundingBox(page, scratch)) throw new DocumentError('DOCUMENT_CORRUPT', 'PDFium could not read the selected page box.', details);
  const bounds = runtime.view(scratch, 16);
  const box: PdfiumBox = [bounds.getFloat32(0, true), bounds.getFloat32(4, true), bounds.getFloat32(8, true), bounds.getFloat32(12, true)];
  if (!box.every(Number.isFinite)) throw new DocumentError('DOCUMENT_CORRUPT', 'PDFium returned an invalid page box.', details);
  return { width, height, rotation, box };
}
