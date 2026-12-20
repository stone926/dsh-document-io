import { createHash } from 'node:crypto';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { DEFAULT_CONFIG } from '../config.js';
import { DocumentError, memoryFailure } from '../errors.js';
import { annotationPlacements, pageVisualIndex } from './pdf-native-annotation-anchors.js';
import { pdfPageText } from './pdf-native-page-text.js';
import type { PdfNativeConfig } from './pdf-native-policy.js';
import type { PdfPageVisual } from './pdf-structure.js';
import { openPdfiumDocument } from './pdfium-engine.js';
import { readPdfiumSource } from './pdfium-engine-document.js';
import { pdfTextStage } from './pdfium-engine-runtime.js';

// A document field query can precede any page reading. Load only the
// necessary page streams in one worker without publishing full text views.
export async function extractPdfAnnotationAnchors(source: string, directory: string, pages: number[], config: PdfNativeConfig) {
  const limit = config.maxArtifactBytes ?? DEFAULT_CONFIG.maxArtifactBytes;
  const bytes = await readPdfiumSource(source, config.maxInputBytes ?? DEFAULT_CONFIG.maxInputBytes, pdfTextStage);
  const document = await openPdfiumDocument(bytes);
  const entries: PdfPageVisual[] = [];
  let size = 2;
  try {
    if (!pages.length || pages.length > (config.maxDocumentPages ?? DEFAULT_CONFIG.maxDocumentPages)
      || pages.some((page, i) => !Number.isSafeInteger(page) || page <= (pages[i - 1] ?? 0) || page > document.pageCount)) {
      throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Invalid PDF annotation pages.', pdfTextStage);
    }
    const placements = annotationPlacements(document.structure?.(config));
    for (const page of pages) {
      const entry: PdfPageVisual = { page };
      try {
        const native = document.readPage(page, limit, config.maxPdfPageImages ?? Number.MAX_SAFE_INTEGER);
        const { characters, replacements } = pdfPageText(native);
        const visual = pageVisualIndex(native, placements.get(page), characters, replacements);
        if (visual) entry.visual = visual;
      } catch (error) {
        // Keep the annotation record when a page cannot supply text.
        if (!(error instanceof DocumentError) || memoryFailure(error) ||
          !['DOCUMENT_CORRUPT', 'DOCUMENT_PARSE_FAILED', 'DOCUMENT_TOO_LARGE'].includes(error.code)) throw error;
      }
      size += Buffer.byteLength(JSON.stringify(entry)) + (entries.length ? 1 : 0);
      if (size > limit) throw new DocumentError('DOCUMENT_TOO_LARGE', 'PDF annotation positions exceed the artifact budget.', pdfTextStage);
      entries.push(entry);
    }
  } finally {
    document.close();
  }
  const anchors = 'anchors.json';
  await writeFile(join(directory, anchors), JSON.stringify(entries), { flag: 'wx', mode: 0o600 });
  return { format: 'pdf', pageCount: document.pageCount, sourceSha256: createHash('sha256').update(bytes).digest('hex'), artifacts: { anchors } };
}
