import { actualTextClaims, PdfActualTextRanges } from './pdf-native-declaration-actual.js';
import { bindUnderDots } from './pdf-native-emphasis.js';
import { bindFontGlyphs, glyphForAlternate } from './pdf-native-declaration-glyphs.js';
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
    const alternates = new Map<number, Extract<BoundDeclaration, { kind: 'ActualText' }>>();
    const pending: typeof source.shows[number][] = [];
    const marked = new Int32Array(source.shows.length + 1);
    if (source.actualText.length) {
      const ranges = new PdfActualTextRanges(objects, native, budget);
      const { claims, conflicts } = actualTextClaims(source, budget);
      for (const claim of claims) {
        const { span } = claim;
        marked[span.showStart]!++;
        marked[span.showEnd]!--;
        const record = !conflicts.has(claim) && ranges.bind(claim);
        if (record) {
          const glyph = glyphForAlternate(objects, record);
          budget.add(records, glyph ?? record);
          if (!glyph && record.kind === 'ActualText' && span.showEnd === span.showStart + 1) alternates.set(span.showStart, record);
        } else issues.unboundActualText++;
      }
    }
    let active = 0;
    for (const show of source.shows) {
      active += marked[show.index]!;
      if (show.font?.cff?.roundMarkId && (!active || active === 1 && alternates.has(show.index))) {
        pending.push(show);
      } else if (!active && hasGlyphDeclaration(show.font) && !bindFontGlyphs(objects, show, native, records, pua, findings, budget)) {
        issues.unboundTextShows++;
      }
    }
    // A mark can precede its owner in the content stream. Resolve the owner
    // after all ordinary declarations, including replacement text, are known.
    const replaced = new Set<BoundDeclaration>();
    const dots = new Set<PdfiumCharacter>();
    if (pending.length) {
      const blocked = new Uint8Array(characters.length);
      for (const record of records) {
        if (record.kind === 'ToUnicode' && !record.finding && record.text === native.slice(record.start, record.end)) continue;
        blocked.fill(1, record.start, record.end);
      }
      for (const show of pending) {
        const alternate = alternates.get(show.index);
        const marks = bindUnderDots(objects, show, native, alternate);
        if (marks && marks.owners.every(owner => !blocked[native.positions.get(owner)!] && !dots.has(owner) && !findings.has(owner))) {
          for (const record of marks.records) budget.add(records, record);
          for (const owner of marks.owners) dots.add(owner);
          if (alternate) replaced.add(alternate);
        } else if (!alternate && !bindFontGlyphs(objects, show, native, records, pua, findings, budget)) {
          issues.unboundTextShows++;
        }
      }
    }
    const accepted = replaced.size ? records.filter(record => !replaced.has(record)) : records;
    const logical = logicalReading(accepted, native, maxCharacters, pua.positions, dots.size ? dots : undefined);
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
