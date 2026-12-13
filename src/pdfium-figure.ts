import { createHash } from 'node:crypto';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { Ptr } from '@embedpdf/engine-runtime';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError } from './errors.js';
import { pageTextGeometry } from './pdfium-engine-clip.js';
import { openPdfiumDocumentHandle, pdfiumPageGeometry, readPdfiumSource } from './pdfium-engine-document.js';
import { addPointer, pdfRasterStage, type PdfiumRuntime } from './pdfium-engine-runtime.js';
import { requireSharp } from './sharp-runtime.js';
import type { DocumentConfig } from './service-types.js';

const invalid = () => new DocumentError('DOCUMENT_RENDER_FAILED', 'The PDF image could not be decoded independently. Read the page image for its composited appearance.', pdfRasterStage);

function pixels(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr, config: Partial<DocumentConfig>) {
  const { api } = runtime;
  if (!api.FPDFImageObj_GetImagePixelSize(object, scratch, addPointer(scratch, 4))) throw invalid();
  const view = runtime.view(scratch, 8);
  const width = view.getUint32(0, true), height = view.getUint32(4, true);
  if (!width || !height) throw invalid();
  if (Math.max(width, height) > (config.maxImageDimension ?? DEFAULT_CONFIG.maxImageDimension)
    || width * height > (config.maxImagePixels ?? DEFAULT_CONFIG.maxImagePixels)) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'Embedded PDF image exceeds the pixel or dimension budget.', pdfRasterStage);
  }
  const bitmap = api.FPDFImageObj_GetBitmap(object);
  if (!bitmap) throw invalid();
  try {
    if (api.FPDFBitmap_GetWidth(bitmap) !== width || api.FPDFBitmap_GetHeight(bitmap) !== height) throw invalid();
    const format = api.FPDFBitmap_GetFormat(bitmap), stride = api.FPDFBitmap_GetStride(bitmap);
    const inputChannels = format === 1 ? 1 : format === 2 ? 3 : format === 3 || format === 4 ? 4 : 0;
    const channels = format === 4 ? 4 : 3;
    const pointer = api.FPDFBitmap_GetBuffer(bitmap);
    if (!pointer || !inputChannels || stride < width * inputChannels || stride > width * inputChannels + 3) throw invalid();
    const raw = runtime.mem.readBytes(pointer, stride * height);
    const data = Buffer.allocUnsafe(width * height * channels);
    let output = 0;
    for (let row = 0; row < height; row++) {
      let at = stride * row;
      for (let x = 0; x < width; x++, at += inputChannels) {
        data[output++] = raw[format === 1 ? at : at + 2]!;
        data[output++] = raw[format === 1 ? at : at + 1]!;
        data[output++] = raw[at]!;
        if (channels === 4) data[output++] = raw[at + 3]!;
      }
    }
    return { data, width, height, channels } as const;
  } finally { api.FPDFBitmap_Destroy(bitmap); }
}

export async function extractPdfFigure(source: string, outputDir: string, page: number, figure: number, config: Partial<DocumentConfig>) {
  const bytes = await readPdfiumSource(source, config.maxInputBytes ?? DEFAULT_CONFIG.maxInputBytes, pdfRasterStage);
  const document = await openPdfiumDocumentHandle(bytes, pdfRasterStage);
  const { runtime, pageCount } = document;
  let bitmap: ReturnType<typeof pixels>;
  try {
    bitmap = document.withPage(page, handle => {
      const scratch = runtime.alloc(32, pdfRasterStage);
      try {
        const { box, rotation } = pdfiumPageGeometry(runtime, handle, scratch, page, pdfRasterStage);
        let found = runtime.nullPointer;
        pageTextGeometry(runtime, handle, scratch, box, rotation, false, undefined, config.maxPdfPageImages,
          (object, index) => { if (index === figure) found = object; });
        if (!found) throw new DocumentError('DOCUMENT_RESOURCE_NOT_FOUND', 'Unknown PDF figure on this page.', pdfRasterStage);
        return pixels(runtime, found, scratch, config);
      } finally { runtime.free(scratch); }
    });
  } finally { document.close(); }
  const { data, width, height, channels } = bitmap;
  const png = await requireSharp(pdfRasterStage)(data, { raw: { width, height, channels }, limitInputPixels: config.maxImagePixels })
    .png().toBuffer();
  if (png.length > Math.min(config.maxImageBytes ?? DEFAULT_CONFIG.maxImageBytes, config.maxArtifactBytes ?? DEFAULT_CONFIG.maxArtifactBytes)) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'Embedded PDF image exceeds the encoded byte budget.', pdfRasterStage);
  }
  await writeFile(join(outputDir, 'figure.png'), png, { flag: 'wx', mode: 0o600 });
  return { format: 'pdf', page, pageCount, figure, width, height, artifacts: { image: 'figure.png' },
    sourceSha256: createHash('sha256').update(bytes).digest('hex'), preparedSha256: createHash('sha256').update(png).digest('hex') };
}
