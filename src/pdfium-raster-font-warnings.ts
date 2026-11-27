import type { Ptr } from '@embedpdf/engine-runtime';
import { pdfiumBaseFont } from './pdfium-engine-font.js';
import type { PdfiumRuntime } from './pdfium-engine-runtime.js';
import { cjkCharsetForFontName, pdfiumCjkLocales, unavailableCjkWarnings } from './pdfium-system-font-files.js';

const FPDF_PAGEOBJ_TEXT = 1;
const FPDF_PAGEOBJ_FORM = 5;
const maxDiagnosticObjects = 100_000;

export function nativeRasterFontWarnings(runtime: PdfiumRuntime, page: Ptr) {
  if (runtime.identity.kind !== 'native' || !runtime.fontPolicy.missing?.length) return [];
  const { api } = runtime;
  const missing = new Set(runtime.fontPolicy.missing);
  const used = new Set<string>();
  const fonts = new Set<Ptr>();
  const objects = [{ handle: page, page: true }];
  let remaining = maxDiagnosticObjects;
  while (objects.length && remaining > 0 && used.size < missing.size) {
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
      const charset = cjkCharsetForFontName(pdfiumBaseFont(runtime, font) ?? '');
      const locale = charset === undefined ? undefined : pdfiumCjkLocales.get(charset);
      if (locale && missing.has(locale)) used.add(locale);
    }
  }
  return unavailableCjkWarnings(used);
}
