import type { PdfActualTextSpan, PdfDeclarationPage, PdfDeclarationShow } from './pdf-native-declaration-source.js';
import type { PdfToUnicodeCode } from './pdf-native-tounicode.js';
import type { PdfOffsetRange } from './pdf-native-source.js';
import type { PdfDeclarationIssues } from './pdf-native-diagnostics.js';
import type { PdfiumCharacter } from './pdfium-engine.js';
import type { PdfSourcePua } from './pdf-native-pua-evidence.js';
import type { MarkEvidence } from './pdf-native-emphasis.js';
import type { SymbolAlternative } from './pdf-native-alternate-symbol.js';
import type { BraceEvidence } from './pdf-native-math-brace.js';
import type { TrueTypeMark } from './pdf-native-truetype-marks.js';
import type { TrueTypeEvidence } from './pdf-native-truetype.js';
import type { PdfCffGlyphEvidence } from './pdf-native-embedded-font.js';
import type { PdfGlyphFinding } from './pdf-native-glyph-readings.js';
import type { RecoveryAssessment } from '../recovery-policy.js';

export interface ActualTextSource {
  pageId: string; type: PdfActualTextSpan['kind']; location: PdfActualTextSpan['location'];
  objectPaths: number[][]; showRange: PdfOffsetRange; paintRange?: PdfActualTextSpan['paintRange'];
  mcids?: PdfActualTextSpan['mcids'];
}

export interface PdfGlyphSource {
  pageId: string; streamId: string; invocation: string; offset: number; operator: PdfDeclarationShow['operator'];
  fontName?: string; fontId: string; objectPath: number[]; stringIndex: number; operandStreamId?: string;
  operandRange: PdfOffsetRange; byteRange: PdfOffsetRange; sourceCode: string; codeCount: number;
}
export function glyphSource(pageId: string, show: PdfDeclarationShow, objectPath: number[], fontId: string,
  stringIndex: number, code: Pick<PdfToUnicodeCode, 'sourceCode' | 'byteOffset' | 'byteLength'>): PdfGlyphSource {
  const string = show.strings[stringIndex]!;
  return { pageId, streamId: show.streamId, invocation: show.invocation, offset: show.offset,
    operator: show.operator, fontName: show.fontName, fontId, objectPath, stringIndex,
    ...(string.streamId && string.streamId !== show.streamId && { operandStreamId: string.streamId }),
    operandRange: [string.range.start, string.range.end], byteRange: [code.byteOffset, code.byteOffset + code.byteLength],
    sourceCode: code.sourceCode, codeCount: 1 };
}

export type ToUnicodeSource = PdfGlyphSource & { cmapId: string; symbol?: SymbolAlternative };

type Declaration = { kind: 'ActualText'; source: ActualTextSource } | { kind: 'ToUnicode'; source: ToUnicodeSource }
  | { kind: 'TrueTypeBrace'; source: BraceEvidence }
  | { kind: 'TrueTypeMark'; source: PdfGlyphSource & TrueTypeMark }
  | { kind: 'EmphasisMark'; source: MarkEvidence }
  | { kind: 'TrueTypeEncoding'; source: ToUnicodeSource & TrueTypeEvidence & {
      encoding: 'WinAnsiEncoding'; issue: 'codespace-width-mismatch'; codespaceBytes: 2; wrapHyphen?: true;
    }; recovery: RecoveryAssessment }
  | { kind: 'CffEncoding'; source: PdfGlyphSource & PdfCffGlyphEvidence; recovery: RecoveryAssessment }
  | { kind: 'Type1Encoding'; source: PdfGlyphSource & { fontProgramId: string; programOffset: number; glyphName: string } };
export type PdfLogicalDeclaration = Declaration & { text: string; nativeRange: PdfOffsetRange; logicalRange: PdfOffsetRange };
export type BoundDeclaration = Declaration & { text: string; start: number; end: number; paintOrder?: number; finding?: PdfGlyphFinding };
export interface PdfLogicalReading {
  logical?: { text: string; characters: PdfiumCharacter[]; declarations: PdfLogicalDeclaration[] };
  declarationIssues?: PdfDeclarationIssues;
}

// One diagnostic per font. Each range of painted bytes, including the
// individual glyph ids, remains addressable in the declarations.
export function fontCodeRepairs(declarations: readonly PdfLogicalDeclaration[]) {
  const byFont = new Map<string, {
    fontId: string; cmapId: string; encoding: string; issue: string; codespaceBytes: number;
    count: number; recovery: RecoveryAssessment; fontProgramId?: string; embeddedFontSha256?: string;
  }>();
  for (const entry of declarations) {
    if (entry.kind !== 'TrueTypeEncoding') continue;
    const { source, recovery } = entry;
    const current = byFont.get(source.fontId);
    if (current) current.count += source.codeCount;
    else byFont.set(source.fontId, {
      fontId: source.fontId, cmapId: source.cmapId, encoding: source.encoding, issue: source.issue,
      codespaceBytes: source.codespaceBytes, count: source.codeCount, recovery,
      ...(source.embedded && { fontProgramId: source.fontProgramId, embeddedFontSha256: source.embeddedFontSha256 }),
    });
  }
  return byFont.size ? [...byFont.values()] : undefined;
}

export function emphasisEvidence(declarations: readonly PdfLogicalDeclaration[]) {
  let count = 0;
  const alternates: { declaration: number; anchor: number; text: string }[] = [];
  for (const [index, entry] of declarations.entries()) {
    if (entry.kind !== 'EmphasisMark') continue;
    count++;
    const { anchor, alternate } = entry.source;
    if (alternate) alternates.push({ declaration: index, anchor, text: alternate.text });
  }
  return count ? { count, ...(alternates.length && { alternates }) } : undefined;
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
  sourcePua: ReadonlyMap<PdfiumCharacter, PdfSourcePua>, dots?: ReadonlySet<PdfiumCharacter>): PdfLogicalReading['logical'] {
  if (!records.length) return;
  records.sort((left, right) => left.start - right.start || left.end - right.end || (left.paintOrder ?? 0) - (right.paintOrder ?? 0));
  const characters: PdfiumCharacter[] = [], declarations: PdfLogicalDeclaration[] = [];
  const decorated = (c: PdfiumCharacter) => dots?.has(c) ? { ...c, underDot: true as const } : c;
  let cursor = 0, offset = 0;
  for (const { start, end, text, paintOrder, finding, ...declaration } of records) {
    const a = native.offsets[start]!, b = native.offsets[end]!;
    if (start < cursor) throw new Error('Overlapping bound PDF declarations.');
    while (cursor < start) characters.push(decorated(native.characters[cursor++]!));
    const previous = declarations.at(-1);
    offset += a - (previous?.nativeRange[1] ?? 0);
    declarations.push({ ...declaration, text, nativeRange: [a, b], logicalRange: [offset, offset + text.length] });
    offset += text.length;
    if (offset > maxCharacters) throw declarationBudgetExceeded;
    const flags = declaration.kind === 'TrueTypeEncoding' ? { sourceUnicode: true as const, unicodeMapError: false }
      : declaration.kind === 'ActualText' ? { actualText: true as const, textObjectIndex: undefined, font: undefined,
      unverifiedFontId: undefined, unicodeMapError: false, isHyphen: undefined } : { sourceUnicode: true as const };
    if (declaration.kind === 'EmphasisMark') {
      cursor = end;
    } else if (declaration.kind === 'Type1Encoding' || declaration.kind === 'CffEncoding' || declaration.kind === 'TrueTypeMark'
      || declaration.kind === 'TrueTypeBrace') {
      characters.push({ ...native.characters[cursor++]!, text, unicodeMapError: false });
    } else if (text === native.slice(start, end)) {
      while (cursor < end) {
        const original = native.characters[cursor++]!;
        characters.push({ ...decorated(original), ...flags, sourcePua: sourcePua.get(original),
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
