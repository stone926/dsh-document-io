import type { PdfiumPage } from './pdfium-engine.js';
import { decodePdfSymbolControlBytes, exactPageCharacters, normalizePdfWrapHyphens } from './pdf-native-source.js';
import { decodePdfPua, pdfReadingReplacements } from './pdf-native-pua.js';
import { pdfGlyphReadings } from './pdf-native-glyph-readings.js';

// Page layout, annotation selection and text projection share a single
// character stream, including all UTF-16 replacement offsets.
export function pdfPageText(native: PdfiumPage) {
  const logical = native.logical;
  const basePage = logical ? { ...native, text: logical.text, characters: logical.characters } : native;
  const declarations = logical?.declarations ?? [];
  const wrapHyphens = normalizePdfWrapHyphens(basePage.text, exactPageCharacters(basePage), declarations);
  const projectedPage = wrapHyphens.lines.size
    ? { ...basePage, text: wrapHyphens.text, characters: wrapHyphens.characters! }
    : basePage;
  const characters = exactPageCharacters(projectedPage);
  const pua = decodePdfPua(projectedPage.text, characters);
  const glyphReadings = pdfGlyphReadings(projectedPage.text, characters);
  const symbolControls = decodePdfSymbolControlBytes(projectedPage.text, characters, declarations);
  const replacements = pdfReadingReplacements(projectedPage.text, pua.audit, glyphReadings, symbolControls.replacements);
  return { declarations, wrapHyphens, projectedPage, characters, pua, glyphReadings, symbolControls, replacements };
}
