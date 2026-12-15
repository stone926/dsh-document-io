import type { Ptr } from '@embedpdf/engine-runtime';
import { pdfiumBaseFont } from './pdfium-engine-font.js';
import type { PdfiumRuntime } from './pdfium-engine-runtime.js';
import { cjkCharsetForFontName, pdfiumCjkLocales, unavailableCjkWarnings } from './pdfium-system-font-files.js';
import { canonicalSymbolFont } from '../font/symbol-maps.js';

const FPDF_PAGEOBJ_TEXT = 1;
const FPDF_PAGEOBJ_FORM = 5;
const maxDiagnosticObjects = 100_000;
const PDF_BASE14_SYMBOLS = new Set(['symbol', 'zapfdingbats']);

function missingCharacterWarnings(runtime: PdfiumRuntime, document: Ptr | undefined): string[] {
  if (!document) return [];
  const { api, mem } = runtime;
  if (typeof api.EPDFDoc_CountMissingCharacters !== 'function') return [];
  const count = api.EPDFDoc_CountMissingCharacters(document);
  if (count <= 0) return [];
  const samples: string[] = [];
  if (typeof api.EPDFDoc_GetMissingCharacter === 'function') {
    const limit = Math.min(count, 8);
    const bufSize = 64;
    const pointer = runtime.alloc(bufSize);
    try {
      for (let i = 0; i < limit; i++) {
        const bytes = api.EPDFDoc_GetMissingCharacter(document, i, pointer, bufSize);
        if (bytes > 0) {
          const raw = Buffer.from(mem.readBytes(pointer, Math.min(bufSize, bytes)));
          const decoded = raw.length >= 2 && raw[1] === 0
            ? raw.toString('utf16le').replace(/\0.*$/, '')
            : raw.toString('utf8').replace(/\0.*$/, '');
          if (decoded) {
            const cp = decoded.codePointAt(0);
            if (cp !== undefined) samples.push(`U+${cp.toString(16).toUpperCase().padStart(4, '0')}`);
          }
        }
      }
    } finally {
      runtime.free(pointer);
    }
  }
  const suffix = samples.length ? ` (sample: ${samples.join(', ')})` : '';
  return [`PDFium reported ${count} missing glyph(s) while rendering this page${suffix}.`];
}

export function nativeRasterFontWarnings(runtime: PdfiumRuntime, page: Ptr, document?: Ptr) {
  const { api } = runtime;
  const missing = new Set(runtime.fontPolicy.missing ?? []);
  const usedMissingLocales = new Set<string>();
  const nonEmbeddedSymbols = new Set<string>();
  const fonts = new Set<Ptr>();
  const objects = [{ handle: page, page: true }];
  let remaining = maxDiagnosticObjects;
  while (objects.length && remaining > 0) {
    const holder = objects.pop()!;
    const count = holder.page ? api.FPDFPage_CountObjects(holder.handle) : api.FPDFFormObj_CountObjects(holder.handle);
    for (let index = 0; index < count && remaining > 0; index++, remaining--) {
      const object = holder.page ? api.FPDFPage_GetObject(holder.handle, index) : api.FPDFFormObj_GetObject(holder.handle, index);
      if (!object) continue;
      const type = api.FPDFPageObj_GetType(object);
      if (type === FPDF_PAGEOBJ_FORM) objects.push({ handle: object, page: false });
      if (type !== FPDF_PAGEOBJ_TEXT) continue;
      const font = api.FPDFTextObj_GetFont(object);
      if (!font || fonts.has(font)) continue;
      fonts.add(font);
      if (api.FPDFFont_GetIsEmbedded(font) !== 0) continue;
      const baseFont = pdfiumBaseFont(runtime, font) ?? '';
      if (missing.size > 0) {
        const charset = cjkCharsetForFontName(baseFont);
        const locale = charset === undefined ? undefined : pdfiumCjkLocales.get(charset);
        if (locale && missing.has(locale)) usedMissingLocales.add(locale);
      }
      const canonical = canonicalSymbolFont(baseFont);
      if (canonical && !PDF_BASE14_SYMBOLS.has(canonical)) {
        nonEmbeddedSymbols.add(baseFont.replace(/^[A-Z]{6}\+/, ''));
      }
    }
  }
  const warnings = [
    ...unavailableCjkWarnings(usedMissingLocales),
    ...missingCharacterWarnings(runtime, document),
  ];
  if (nonEmbeddedSymbols.size > 0) {
    const list = [...nonEmbeddedSymbols].sort().slice(0, 8).join(', ');
    warnings.push(`PDF page references non-embedded symbol font(s) (${list}); rendered glyphs depend on host font availability.`);
  }
  return warnings;
}
