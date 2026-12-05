import { actualTextClaims, PdfActualTextRanges } from './pdf-native-declaration-actual.js';
import { bindFontGlyphs } from './pdf-native-declaration-glyphs.js';
import type { PdfDeclarationFont } from './pdf-native-declaration-objects.js';
import { declarationBudgetExceeded, logicalReading, PdfDeclarationPageBudget, PdfNativeRanges, structureDeclarationIssues,
  type BoundDeclaration, type PdfLogicalReading } from './pdf-native-declaration-reading.js';
import type { PdfiumCharacter } from './pdfium-engine.js';
import type { PdfiumDeclarationObjects } from './pdfium-engine-objects.js';
import type { PdfSourcePua } from './pdf-native-embedded-font.js';

export type { PdfLogicalDeclaration, PdfLogicalReading } from './pdf-native-declaration-reading.js';

export const hasGlyphDeclaration = (font: PdfDeclarationFont | undefined) => !!(font?.toUnicode || font?.type1 || font?.cidFont || font?.simpleEncoding);

export function bindPdfDeclarations(objects: PdfiumDeclarationObjects, characters: PdfiumCharacter[], text: string,
  maxCharacters: number): PdfLogicalReading {
  const { source } = objects;
  const structureIssues = structureDeclarationIssues(source);
  const issues = structureIssues ? { ...structureIssues } : { unboundActualText: 0, unboundTextShows: 0 };
  try {
    const budget = new PdfDeclarationPageBudget();
    const native = new PdfNativeRanges(characters, text);
    const records: BoundDeclaration[] = [];
    const sourcePua = new Map<PdfiumCharacter, PdfSourcePua>();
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
      if (!active && hasGlyphDeclaration(show.font) && !bindFontGlyphs(objects, show, native, records, sourcePua, budget)) issues.unboundTextShows++;
    }
    const logical = logicalReading(records, native, maxCharacters, sourcePua);
    for (const [character, proof] of sourcePua) character.sourcePua = proof;
    return { ...(logical && { logical }),
      ...((structureIssues || issues.unboundActualText || issues.unboundTextShows) && { declarationIssues: issues }) };
  } catch (error) {
    if (error !== declarationBudgetExceeded) throw error;
    return { declarationIssues: { ...structureIssues, unboundActualText: (structureIssues?.unboundActualText ?? 0) + source.actualText.length,
      unboundTextShows: source.shows.filter(show => hasGlyphDeclaration(show.font)).length, budgetExceeded: true } };
  }
}
