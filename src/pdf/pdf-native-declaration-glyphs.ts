import type { PdfDeclarationFont, PdfDeclarationShow } from './pdf-native-declaration-source.js';
import { alternateSymbol } from './pdf-native-alternate-symbol.js';
import { bindMathBrace } from './pdf-native-math-brace.js';
import { misplacedByteTargets, pdfToUnicodeDecoder, type PdfToUnicodeCode, type PdfToUnicodeDecoder } from './pdf-native-tounicode.js';
import { glyphSource, PdfDeclarationPageBudget, PdfNativeRanges, type BoundDeclaration, type PdfGlyphSource } from './pdf-native-declaration-reading.js';
import type { ObjectCharacter, PdfiumDeclarationObjects, PdfiumPaint } from './pdfium-engine-objects.js';
import { possibleMarkPlacement } from './pdf-native-emphasis.js';
import { isPdfiumWrapHyphen } from './pdf-native-source.js';
import { recoveryAssessment } from '../recovery-policy.js';
import { hasPua } from '../font/symbol-maps.js';
import { type1MathGlyphText } from './pdf-native-type1-encoding.js';
import type { PdfPuaGlyphs } from './pdf-native-pua-glyph.js';
import { cffGlyphAdmission, cffGlyphText, type PdfCffGlyphEvidence } from './pdf-native-embedded-font.js';
import { glyphNameMapping } from '../font/font-glyph-names.js';
import { selectFontPuaCandidate } from '../font/font-pua-policy.js';
import type { PdfGlyphFinding, PdfGlyphFindingDetail } from './pdf-native-glyph-readings.js';
import type { PdfiumCharacter } from './pdfium-engine.js';

const decoders = new WeakMap<PdfDeclarationFont, PdfToUnicodeDecoder | undefined>();

function decoder(font: PdfDeclarationFont) {
  if (!decoders.has(font)) decoders.set(font, pdfToUnicodeDecoder(font));
  return decoders.get(font);
}

export function glyphForAlternate(objects: PdfiumDeclarationObjects, record: BoundDeclaration) {
  if (record.kind !== 'ActualText' || record.text.length !== 1 || record.end !== record.start + 1) return;
  const [a, b] = record.source.showRange;
  const show = objects.source.shows[a], object = objects.shows[a];
  if (b !== a + 1 || !show?.font?.cidFont || object?.glyphs.length !== 1 || show.strings.length !== 1
    || show.strings[0]!.bytes.length !== 2) return;
  const codes = decoder(show.font)?.(show.strings[0]!.bytes);
  if (codes?.length !== 1) return;
  const character = object.glyphs[0]!.character;
  return character.text === record.text ? bindMathBrace(objects, show, codes[0]!, character, record.start, 0, record.source)
    : alternateSymbol(objects, show, object, codes[0]!, record);
}

function glyphGroups(objects: PdfiumDeclarationObjects, object: PdfiumPaint, count: number, vertical: boolean): ObjectCharacter[][] | undefined {
  const { glyphs } = object;
  if (count === 1) return glyphs.length ? [glyphs] : undefined;
  if (glyphs.length < count || !glyphs.length) return;
  const axis = objects.advanceAxis(glyphs[0]!.index, vertical);
  if (!axis) return;
  const groups: ObjectCharacter[][] = [];
  let previous: [number, number] | undefined;
  for (const glyph of glyphs) {
    const at = objects.origin(glyph.index);
    if (!at) return;
    if (!previous || previous[0] !== at[0] || previous[1] !== at[1]) {
      if (previous && (at[0] - previous[0]) * axis[0] + (at[1] - previous[1]) * axis[1] <= 0) return;
      groups.push([]);
    }
    groups[groups.length - 1]!.push(glyph);
    previous = at;
  }
  if (groups.length === count) return groups;
}

// PDFium can report a single blank for several literal spaces in one
// operand. Recover exact positions on either side only when the entire
// object aligns. Leave the blank unbound: it has no unique source byte.
function groupsAcrossSpaces(objects: PdfiumDeclarationObjects, object: PdfiumPaint, show: PdfDeclarationShow,
  native: PdfNativeRanges, count: number, budget: PdfDeclarationPageBudget): (ObjectCharacter[] | undefined)[] | undefined {
  const { font } = show;
  if (font?.subtype !== 'TrueType' || font.unverifiedEncoding || font.forwardEncoding?.baseNames?.[32] !== 'space'
    || font.glyphDifferences?.has(32) || !object.glyphs.length || object.glyphs.length >= count) return;
  const target = misplacedByteTargets(font.toUnicode);
  if (!target || target(32) !== ' ') return;
  budget.spend(count);
  const drawn = glyphGroups(objects, object, object.glyphs.length, false);
  if (!drawn) return;
  const start = native.positions.get(drawn[0]![0]!.character);
  if (start === undefined) return;
  const aligned: (ObjectCharacter[] | undefined)[] = [];
  let i = 0;
  for (const { bytes } of show.strings) {
    for (let j = 0; j < bytes.length; j++) {
      const byte = bytes[j]!;
      if (byte === 32 && bytes[j - 1] === 32) {
        aligned.push(undefined);
        continue;
      }
      const group = drawn[i], c = group?.[0]?.character;
      if (!c || c.generated || native.positions.get(c) !== start + i || c.text !== target(byte)
        || (c.text === ' ') !== (byte === 32)) return;
      i++;
      aligned.push(byte === 32 && bytes[j + 1] === 32 ? undefined : group);
    }
  }
  if (i === drawn.length && aligned.length === count) return aligned;
}

function needsGlyphRecovery(character: { text: string; unicodeMapError?: boolean }): boolean {
  return !!character.unicodeMapError || isInvalidUnicodeTarget(character.text);
}

const isInvalidUnicodeTarget = (text: string) => /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ufffd\p{Cs}]/u.test(text);

// Standard homoglyph semantic refinements in PDF ToUnicode tables (e.g.
// /hyphen refined to non-breaking hyphen U+2011, soft hyphen U+00AD, or minus
// U+2212; /space refined to NBSP U+00A0).
const TOUNICODE_REFINEMENTS = new Map<string, ReadonlySet<string>>([
  ['-', new Set(['\u2010', '\u2011', '\u00ad', '\u2212'])],
  [' ', new Set(['\u00a0'])],
]);

function isEquivalentToUnicodeRefinement(encodingText: string, declaredText: string): boolean {
  return TOUNICODE_REFINEMENTS.get(encodingText)?.has(declaredText) === true;
}

function isVerifiedType3AglGlyph(
  font: PdfDeclarationFont,
  code: PdfToUnicodeCode,
  character: PdfiumCharacter,
  byte: number,
): boolean {
  if (font.subtype !== 'Type3' || code.byteLength !== 1 || code.status !== 'unmapped' || font.unverifiedEncoding) {
    return false;
  }
  const encodingName = font.glyphDifferences?.get(byte);
  const encodingText = encodingName ? glyphNameMapping(encodingName)?.text : undefined;
  return Boolean(
    encodingText && encodingText === character.text && !hasPua(encodingText) && !isInvalidUnicodeTarget(encodingText),
  );
}

function glyphFinding(font: PdfDeclarationFont, code: PdfToUnicodeCode, character: PdfiumCharacter, byte: number,
  glyph: PdfCffGlyphEvidence | undefined): PdfGlyphFindingDetail | undefined {
  const glyphName = glyph?.glyphName ?? font.glyphDifferences?.get(byte) ?? font.cff?.codeToName.get(byte);
  if (code.status === 'mapped') {
    if (isInvalidUnicodeTarget(code.text)) return { reason: 'tounicode-invalid-target', declaredText: code.text };
    if (hasPua(code.text)) return;
    const encodingName = font.forwardEncoding?.differences.get(byte) ?? font.forwardEncoding?.baseNames?.[byte];
    const trustedName = glyph && cffGlyphAdmission(glyph) ? glyph.glyphName : !font.cff ? encodingName : undefined;
    const encodingText = trustedName && (glyph ? cffGlyphText(trustedName) : glyphNameMapping(trustedName)?.text);
    if (trustedName && encodingText && encodingText !== code.text && !isEquivalentToUnicodeRefinement(encodingText, code.text)) {
      return { reason: 'tounicode-encoding-disagreement', declaredText: code.text, encodingText, glyphName: trustedName };
    }
    if (!encodingText && font.unverifiedEncoding === 'partial-symbolic-tounicode' && glyphName && /[^\x20-\x7e]/u.test(code.text)
      && glyphNameMapping(glyphName)?.kind === 'agl' && cffGlyphText(glyphName) === code.text) {
      return { reason: 'tounicode-unverified-glyph', declaredText: code.text, glyphName };
    }
    return;
  }
  if (hasPua(character.text) || /[\r\n]/u.test(character.text)) return;
  if (isVerifiedType3AglGlyph(font, code, character, byte)) return;
  if (code.byteLength === 1 && !font.unverifiedEncoding && code.status === 'invalid' && !needsGlyphRecovery(character)) {
    const targetFn = misplacedByteTargets(font.toUnicode);
    if (targetFn) {
      const misplaced = targetFn(byte);
      if (font.subtype === 'Type3') {
        const encodingName = font.glyphDifferences?.get(byte);
        const encodingText = encodingName ? glyphNameMapping(encodingName)?.text : undefined;
        if (misplaced && misplaced === character.text && !hasPua(misplaced) && !isInvalidUnicodeTarget(misplaced)
          && encodingName && encodingName !== '.notdef' && (!encodingText || encodingText === misplaced)) {
          return;
        }
      } else if (font.subtype === 'Type1' || font.subtype === 'MMType1') {
        const encodingName = glyphName ?? font.forwardEncoding?.differences.get(byte) ?? font.forwardEncoding?.baseNames?.[byte];
        const encodingText = encodingName ? glyphNameMapping(encodingName)?.text : undefined;
        if (encodingText && encodingText === character.text && !hasPua(encodingText) && !isInvalidUnicodeTarget(encodingText)
          && (misplaced === undefined || misplaced === encodingText)) {
          return;
        }
      }
    }
  }
  const unknownEncoding = font.unverifiedEncoding === 'cid-identity-unmapped'
    || font.unverifiedEncoding === 'symbolic-unmapped-truetype'
    || code.status === 'unmapped' && font.unresolvedFallback?.();
  const opaqueGlyph = glyphName && !cffGlyphText(glyphName);
  if (needsGlyphRecovery(character) || unknownEncoding || opaqueGlyph || code.status === 'invalid' || code.status === 'ambiguous') {
    return { reason: 'unresolved-font-code', backendText: character.text, ...(glyphName && { glyphName }) };
  }
}

export function bindFontGlyphs(objects: PdfiumDeclarationObjects, show: PdfDeclarationShow, native: PdfNativeRanges,
  records: BoundDeclaration[], pua: PdfPuaGlyphs, findings: Map<PdfiumCharacter, PdfGlyphFinding>, budget: PdfDeclarationPageBudget): boolean {
  const object = objects.shows[show.index], font = show.font;
  if (show.conditional || !object || !font) return false;
  const needsRecovery = object.glyphs.some(glyph => needsGlyphRecovery(glyph.character));
  const proofCandidates = !!(font.cidFont || font.type1 || font.simpleEncoding || font.cff);
  const nativePua = proofCandidates && object.glyphs.some(glyph => hasPua(glyph.character.text));
  if (!font.toUnicode && !font.unverifiedEncoding && !needsRecovery && !nativePua
    && !(font.subtype === 'Type3' && font.glyphDifferences?.size)) return true;
  const type1Program = font.type1 && needsRecovery && objects.usesEmbeddedFont(object) ? font.type1.program() : undefined;
  const cff = font.cff;
  const embedded = !!font.trueType && objects.usesEmbeddedFont(object);
  const digest = cff || type1Program || embedded ? objects.embeddedFontSha256(object) : undefined;
  const type1 = type1Program && type1Program.sha256 === digest ? type1Program.glyphs : undefined;
  const decode = decoder(font);
  if (!decode) return false;
  const strings: PdfToUnicodeCode[][] = [];
  let count = 0, complete = true;
  for (const string of show.strings) {
    budget.spend(string.bytes.length);
    const codes = decode(string.bytes);
    if (!codes) return false;
    strings.push(codes);
    count += codes.length;
  }
  if (!count) return complete;
  budget.spend(object.glyphs.length);
  const vertical = !!font.encoding && 'name' in font.encoding && font.encoding.name.endsWith('-V');
  const groups = glyphGroups(objects, object, count, vertical)
    ?? groupsAcrossSpaces(objects, object, show, native, count, budget);
  if (!groups) return false;

  let index = 0;
  for (const [stringIndex, codes] of strings.entries()) {
    const string = show.strings[stringIndex]!;
    let run: (BoundDeclaration & { kind: 'ToUnicode' | 'TrueTypeEncoding' }) | undefined;
    for (const code of codes) {
      const group = groups[index++];
      if (!group) { complete = false; continue; }
      const byte = string.bytes[code.byteOffset]!;
      const character = group[0]!.character;
      const recover = code.status === 'unmapped' && code.byteLength === 1 && group.length === 1 && needsGlyphRecovery(character);
      const glyph = recover ? type1?.get(byte) : undefined;
      const legacyType1 = glyph && type1MathGlyphText(glyph.name);
      const cffResolution = code.byteLength === 1 && digest && (recover || code.status === 'mapped' && !hasPua(code.text))
        ? cff?.resolveGlyph(byte, digest) : undefined;
      const cffGlyph = cffResolution?.kind === 'glyph' ? cffResolution.evidence : undefined;
      const cffText = recover && cffGlyph && !hasPua(character.text) && cffGlyphText(cffGlyph.glyphName);
      const cffRecovery = cffGlyph && cffText && selectFontPuaCandidate([{ rule: 'source-glyph-name', text: cffText,
        admission: cffGlyphAdmission(cffGlyph), evidence: cffGlyph }]);
      const start = native.positions.get(group[0]!.character), last = native.positions.get(group.at(-1)!.character);
      if (start === undefined && last === undefined) {
        if (code.status !== 'mapped' && code.status !== 'unmapped') complete = false;
        continue;
      }
      if (start === undefined || last === undefined || last - start + 1 !== group.length ||
          group.some((glyph, i) => native.positions.get(glyph.character) !== start + i)) {
        complete = false;
        continue;
      }
      const end = last + 1;
      const wrapHyphen = byte === 0x2d && isPdfiumWrapHyphen(character);
      const decoded = wrapHyphen ? '-' : character.text;
      const repair = code.status === 'invalid' && group.length === 1 && code.byteLength === 1
        && !character.generated && font.trueType?.(byte, decoded, embedded, digest);
      if (repair && !possibleMarkPlacement(native, character)) {
        // A PDFium sentinel has its own native-to-logical substitution. Keep
        // it separate so adjacent characters retain their original geometry.
        if (!wrapHyphen && run?.kind === 'TrueTypeEncoding' && !run.source.wrapHyphen
          && run.end === start && run.source.byteRange[1] === code.byteOffset) {
          run.end = end;
          run.text += character.text;
          run.source.byteRange[1]++;
          run.source.sourceCode += code.sourceCode;
          run.source.codeCount++;
          if (run.source.embedded && repair.embedded) run.source.glyphIds.push(repair.glyphIds[0]!);
          budget.spend(4);
        } else {
          if (run) budget.add(records, run);
          const at = glyphSource(objects.source.pageId, show, object.path, font.id, stringIndex, code);
          run = { kind: 'TrueTypeEncoding', text: decoded, start, end, source: {
            ...at, ...repair, cmapId: font.toUnicodeId!, encoding: 'WinAnsiEncoding',
            issue: 'codespace-width-mismatch', codespaceBytes: 2, ...(wrapHyphen && { wrapHyphen: true }),
          }, recovery: recoveryAssessment({ sourceLayer: 'original', decision: 'accept',
            evidenceStatus: repair.embedded ? 'verified' : 'supported',
            derivation: repair.embedded ? 'normative-decoding' : 'heuristic' }) };
        }
        continue;
      }
      if (code.status !== 'mapped' && code.status !== 'unmapped') complete = false;
      const privateUseText = code.status === 'mapped' ? code.text : character.text;
      let source: PdfGlyphSource | undefined;
      if (proofCandidates && group.length === 1 && (code.status === 'mapped' || code.status === 'unmapped') && hasPua(privateUseText)) {
        source = glyphSource(objects.source.pageId, show, object.path, font.id, stringIndex, code);
        pua.bind(object, font, character, privateUseText, source);
      }
      if (group.length === 1 && character.unicodeMapError && isVerifiedType3AglGlyph(font, code, character, byte)) {
        character.unicodeMapError = false;
      }
      const detail = group.length === 1 && glyphFinding(font, code, character, byte, cffGlyph);
      const brace = font.cidFont && group.length === 1 && bindMathBrace(objects, show, code, character, start, stringIndex);
      if (brace) {
        if (run) { budget.add(records, run); run = undefined; }
        budget.add(records, brace);
        continue;
      }
      const markDigest = font.mark && group.length === 1 && code.byteLength === 1
        && (code.status === 'unmapped' && detail && detail.reason === 'unresolved-font-code'
          || code.status === 'mapped' && !detail && code.text === character.text && /^[!-~]$/u.test(code.text))
        && objects.usesEmbeddedFont(object) && objects.embeddedFontSha256(object);
      const mark = markDigest && font.mark?.(byte, markDigest, character, code.status === 'mapped' ? code.text : undefined);
      if (mark) {
        if (run) { budget.add(records, run); run = undefined; }
        const at = glyphSource(objects.source.pageId, show, object.path, font.id, stringIndex, code);
        budget.add(records, { kind: 'TrueTypeMark', start, end, text: mark.text, source: { ...at, ...mark.source } });
        continue;
      }
      const ordinary = code.status === 'mapped' && group.length === 1 && code.text === character.text
        && !detail && !hasPua(code.text);
      if (code.status === 'mapped' && ordinary && run?.kind === 'ToUnicode' && run.end === start && run.source.byteRange[1] === code.byteOffset) {
        run.end = end;
        run.text += code.text;
        run.source.byteRange[1] += code.byteLength;
        run.source.sourceCode += code.sourceCode;
        run.source.codeCount++;
        budget.spend(code.text.length + code.sourceCode.length);
        continue;
      }
      if (run) { budget.add(records, run); run = undefined; }
      if (code.status !== 'mapped' && !legacyType1 && !cffRecovery && !detail) continue;
      source ??= glyphSource(objects.source.pageId, show, object.path, font.id, stringIndex, code);
      const finding = detail ? { ...detail, source } : undefined;
      if (code.status === 'mapped') {
        const next: BoundDeclaration & { kind: 'ToUnicode' } = { kind: 'ToUnicode', text: code.text, start, end,
          source: { ...source, cmapId: font.toUnicodeId! }, ...(finding && { finding }) };
        if (ordinary) run = next;
        else budget.add(records, next);
      } else if (glyph && legacyType1 && !pua.positions.has(character)) {
        budget.add(records, { kind: 'Type1Encoding', text: glyph.text, start, end, source: { ...source,
          fontProgramId: font.type1!.programId, programOffset: glyph.programOffset, glyphName: glyph.name } });
      } else if (cffGlyph && cffRecovery) {
        budget.add(records, { kind: 'CffEncoding', text: cffRecovery.selected.text, start, end,
          source: { ...source, ...cffGlyph }, recovery: cffRecovery.recovery });
      } else if (finding) {
        budget.spend(JSON.stringify(finding).length);
        findings.set(character, finding);
      }
    }
    if (run) budget.add(records, run);
  }
  return complete;
}
