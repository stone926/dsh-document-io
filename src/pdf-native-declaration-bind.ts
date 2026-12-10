import { actualTextClaims, PdfActualTextRanges } from './pdf-native-declaration-actual.js';
import { bindFontGlyphs } from './pdf-native-declaration-glyphs.js';
import type { PdfDeclarationFont } from './pdf-native-declaration-objects.js';
import { declarationBudgetExceeded, logicalReading, PdfDeclarationPageBudget, PdfNativeRanges, structureDeclarationIssues,
  type BoundDeclaration, type PdfLogicalReading } from './pdf-native-declaration-reading.js';
import type { PdfiumCharacter } from './pdfium-engine.js';
import type { PdfiumDeclarationObjects } from './pdfium-engine-objects.js';
import { PdfPuaGlyphs } from './pdf-native-pua-glyph.js';
import type { PdfGlyphFinding } from './pdf-native-glyph-readings.js';

export type { PdfLogicalDeclaration, PdfLogicalReading } from './pdf-native-declaration-reading.js';

export const hasGlyphDeclaration = (font: PdfDeclarationFont | undefined) =>
  !!(font?.toUnicode || font?.type1 || font?.cff || font?.cidFont || font?.simpleEncoding || font?.unverifiedEncoding || font?.subtype === 'Type3');

export function bindPdfDeclarations(objects: PdfiumDeclarationObjects, characters: PdfiumCharacter[], text: string,
  maxCharacters: number): PdfLogicalReading {
  const { source } = objects;
  const structureIssues = structureDeclarationIssues(source);
  const issues = structureIssues ? { ...structureIssues } : { unboundActualText: 0, unboundTextShows: 0 };
  try {
    const budget = new PdfDeclarationPageBudget();
    const native = new PdfNativeRanges(characters, text);
    const records: BoundDeclaration[] = [];
    const pua = new PdfPuaGlyphs(objects, budget);
    const findings = new Map<PdfiumCharacter, PdfGlyphFinding>();
    const marked = new Int32Array(source.shows.length + 1);
    if (source.actualText.length) {
      const ranges = new PdfActualTextRanges(objects, native, budget);
      const { claims, conflicts } = actualTextClaims(source, budget);
      for (const claim of claims) {
        const { span } = claim;
        marked[span.showStart]!++;
        marked[span.showEnd]!--;
        const record = !conflicts.has(claim) && ranges.bind(claim);
        if (record) budget.add(records, record);
        else issues.unboundActualText++;
      }
    }
    let active = 0;
    for (const show of source.shows) {
      active += marked[show.index]!;
      if (!active && hasGlyphDeclaration(show.font) && !bindFontGlyphs(objects, show, native, records, pua, findings, budget)) issues.unboundTextShows++;
    }
    const logical = logicalReading(records, native, maxCharacters, pua.positions);
    for (const [character, proof] of pua.positions) character.sourcePua = proof;
    for (const [character, finding] of findings) character.glyphFinding = finding;
    return { ...(logical && { logical }),
      ...((structureIssues || issues.unboundActualText || issues.unboundTextShows) && { declarationIssues: issues }) };
  } catch (error) {
    if (error !== declarationBudgetExceeded) throw error;
    return { declarationIssues: { ...structureIssues, unboundActualText: (structureIssues?.unboundActualText ?? 0) + source.actualText.length,
      unboundTextShows: source.shows.filter(show => hasGlyphDeclaration(show.font)).length, budgetExceeded: true } };
  }
}
