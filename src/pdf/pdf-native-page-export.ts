import { createHash } from 'node:crypto';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { DEFAULT_CONFIG } from '../config.js';
import { DocumentError } from '../errors.js';
import { checkedExportBytes } from '../export-options.js';
import { openPdfiumDocumentHandle, readPdfiumSource } from './pdfium-engine-document.js';
import type { PdfNativeConfig } from './pdf-native-policy.js';
import { resolvePages, type PageSelection } from '../view/pages.js';

const stage = { stage: 'export-pdf', backend: 'pdfium' };
const digest = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');
const invalid = () => new DocumentError('DOCUMENT_INVALID_OUTPUT', 'PDFium could not produce a complete PDF page selection.', stage);
const FPDF_NO_INCREMENTAL = 2;

export async function copyPdfPages(source: string, outputDir: string, selection: PageSelection, config: PdfNativeConfig) {
  const bytes = await readPdfiumSource(source, config.maxInputBytes ?? DEFAULT_CONFIG.maxInputBytes, stage);
  const limit = config.maxDocumentPages ?? DEFAULT_CONFIG.maxDocumentPages;
  const input = await openPdfiumDocumentHandle(bytes, stage);
  const { pageCount, runtime } = input;
  const { api, mem } = runtime;
  let output = runtime.nullPointer, size = runtime.nullPointer, data = runtime.nullPointer;
  let copy: Buffer;
  let selected: number[];
  try {
    selected = resolvePages(selection, pageCount, limit);
    if (!selected.length || selected.length > limit || selected.some(n => !Number.isSafeInteger(n) || n < 1 || n > pageCount)) {
      throw new DocumentError('DOCUMENT_PAGE_OUT_OF_RANGE', `Select up to ${limit} pages from 1 to ${pageCount}.`, stage);
    }
    output = api.FPDF_CreateNewDocument();
    if (!output || !api.FPDF_ImportPages(output, input.handle, selected.join(','), 0)
      || api.FPDF_GetPageCount(output) !== selected.length) throw invalid();
    size = runtime.alloc(8, stage);
    mem.writeBytes(size, new Uint8Array(8));
    data = api.EPDF_SaveDocumentToOwnedBuffer(output, FPDF_NO_INCREMENTAL, size);
    if (!data) throw invalid();
    const length = runtime.readSize(size);
    if (!Number.isSafeInteger(length) || length < 8) throw invalid();
    checkedExportBytes(length, config.maxArtifactBytes ?? DEFAULT_CONFIG.maxArtifactBytes);
    copy = Buffer.from(mem.readBytes(data, length));
  } finally {
    if (data) api.EPDF_FreeBuffer(data);
    if (size) runtime.free(size);
    if (output) api.FPDF_CloseDocument(output);
    input.close();
  }
  const verified = await openPdfiumDocumentHandle(copy, stage);
  try {
    if (verified.pageCount !== selected.length) throw invalid();
    for (let i = 1; i <= verified.pageCount; i++) verified.withPage(i, () => {});
  } finally { verified.close(); }
  const document = 'selection.pdf';
  await writeFile(join(outputDir, document), copy, { flag: 'wx', mode: 0o600 });
  return { format: 'pdf', artifacts: { document }, sourceSha256: digest(bytes), preparedSha256: digest(copy),
    pageCount, selectedCount: selected.length };
}
