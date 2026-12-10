import type { PdfActualTextSpan, PdfDeclarationPage, PdfDeclarationShow } from './pdf-native-declaration-source.js';
import type { PdfOffsetRange } from './pdf-native-source.js';
import type { PdfDeclarationIssues } from './pdf-native-diagnostics.js';
import type { PdfiumCharacter } from './pdfium-engine.js';
import type { PdfSourcePua } from './pdf-native-pua-evidence.js';
import type { PdfCffGlyphEvidence } from './pdf-native-embedded-font.js';
import type { PdfGlyphFinding } from './pdf-native-glyph-readings.js';
import type { RecoveryAssessment } from './recovery-policy.js';

interface ActualTextSource {
  pageId: string; type: PdfActualTextSpan['kind']; location: PdfActualTextSpan['location'];
  objectPaths: number[][]; showRange: PdfOffsetRange; paintRange?: PdfActualTextSpan['paintRange'];
  mcids?: PdfActualTextSpan['mcids'];
}

export interface PdfGlyphSource {
  pageId: string; streamId: string; invocation: string; offset: number; operator: PdfDeclarationShow['operator'];
  fontName?: string; fontId: string; objectPath: number[]; stringIndex: number; operandStreamId?: string;
  operandRange: PdfOffsetRange; byteRange: PdfOffsetRange; sourceCode: string; codeCount: number;
}
export type ToUnicodeSource = PdfGlyphSource & { cmapId: string };

type Declaration = { kind: 'ActualText'; source: ActualTextSource } | { kind: 'ToUnicode'; source: ToUnicodeSource }
  | { kind: 'CffEncoding'; source: PdfGlyphSource & PdfCffGlyphEvidence; recovery: RecoveryAssessment }
  | { kind: 'Type1Encoding'; source: PdfGlyphSource & { fontProgramId: string; programOffset: number; glyphName: string } };
export type PdfLogicalDeclaration = Declaration & { text: string; nativeRange: PdfOffsetRange; logicalRange: PdfOffsetRange };
export type BoundDeclaration = Declaration & { text: string; start: number; end: number; paintOrder?: number; finding?: PdfGlyphFinding };
export interface PdfLogicalReading {
  logical?: { text: string; characters: PdfiumCharacter[]; declarations: PdfLogicalDeclaration[] };
  declarationIssues?: PdfDeclarationIssues;
}

export function structureDeclarationIssues(source: PdfDeclarationPage): PdfLogicalReading['declarationIssues'] {
  if (source.unboundStructureActualText || source.structureInspectionUnavailable) {
    return { unboundActualText: source.unboundStructureActualText ?? 0, unboundTextShows: 0,
      ...(source.structureInspectionUnavailable && { structureInspectionUnavailable: true }) };
  }
}

export const declarationBudgetExceeded = Symbol('page-declaration-budget');

export class PdfDeclarationPageBudget {
  private remaining = 2_000_000;
  private remainingMetadata = 8 * 1024 ** 2;
  spend(units: number) {
    this.remaining -= units;
    if (this.remaining < 0) throw declarationBudgetExceeded;
  }
  add(records: BoundDeclaration[], record: BoundDeclaration) {
    this.remainingMetadata -= JSON.stringify(record).length;
    if (this.remainingMetadata < 0 || records.length >= 32_000) throw declarationBudgetExceeded;
    records.push(record);
  }
}

export class PdfNativeRanges {
  readonly positions = new Map<PdfiumCharacter, number>();
  readonly offsets = [0];
  readonly nonGenerated = [0];

  constructor(readonly characters: PdfiumCharacter[], readonly text: string) {
    for (const [i, character] of characters.entries()) {
      this.positions.set(character, i);
      this.offsets.push(this.offsets[i]! + character.text.length);
      this.nonGenerated.push(this.nonGenerated[i]! + Number(!character.generated));
    }
  }

  slice(start: number, end: number) {
    return this.text.slice(this.offsets[start], this.offsets[end]);
  }
}

export function logicalReading(records: BoundDeclaration[], native: PdfNativeRanges, maxCharacters: number,
  sourcePua: ReadonlyMap<PdfiumCharacter, PdfSourcePua>): PdfLogicalReading['logical'] {
  if (!records.length) return;
  records.sort((left, right) => left.start - right.start || left.end - right.end || (left.paintOrder ?? 0) - (right.paintOrder ?? 0));
  const characters: PdfiumCharacter[] = [], declarations: PdfLogicalDeclaration[] = [];
  let cursor = 0, offset = 0;
  for (const { start, end, text, paintOrder, finding, ...declaration } of records) {
    const a = native.offsets[start]!, b = native.offsets[end]!;
    if (start < cursor) throw new Error('Overlapping bound PDF declarations.');
    while (cursor < start) characters.push(native.characters[cursor++]!);
    const previous = declarations.at(-1);
    offset += a - (previous?.nativeRange[1] ?? 0);
    declarations.push({ ...declaration, text, nativeRange: [a, b], logicalRange: [offset, offset + text.length] });
    offset += text.length;
    if (offset > maxCharacters) throw declarationBudgetExceeded;
    const flags = declaration.kind === 'ActualText' ? { actualText: true as const, textObjectIndex: undefined, font: undefined,
      unverifiedFontId: undefined, unicodeMapError: false, isHyphen: undefined } : { sourceUnicode: true as const };
    if (declaration.kind === 'Type1Encoding' || declaration.kind === 'CffEncoding') {
      characters.push({ ...native.characters[cursor++]!, text, unicodeMapError: false });
    } else if (text === native.slice(start, end)) {
      while (cursor < end) {
        const original = native.characters[cursor++]!;
        characters.push({ ...original, ...flags, sourcePua: sourcePua.get(original),
          ...(finding && cursor === start + 1 && { glyphFinding: finding, unverifiedFontId: finding.source.fontId }) });
      }
    } else if (end - start === 1 && ([...text].length === 1 || sourcePua.has(native.characters[start]!))) {
      const original = native.characters[start]!;
      characters.push({ ...original, ...flags, text, unicodeMapError: false, sourcePua: sourcePua.get(original),
        ...(finding && { glyphFinding: finding, unverifiedFontId: finding.source.fontId }) });
      cursor = end;
    } else {
      let first = true;
      for (const scalar of text) {
        characters.push({ text: scalar, bbox: null, fontName: undefined, fontSize: 0, generated: false, unicodeMapError: false, ...flags,
          ...(first && finding && { glyphFinding: finding, unverifiedFontId: finding.source.fontId }) });
        first = false;
      }
      cursor = end;
    }
  }
  if (offset + native.text.length - native.offsets[cursor]! > maxCharacters) throw declarationBudgetExceeded;
  while (cursor < native.characters.length) characters.push(native.characters[cursor++]!);
  return { text: characters.map(character => character.text).join(''), characters, declarations };
}
