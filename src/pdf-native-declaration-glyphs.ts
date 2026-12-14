import type { PdfDeclarationFont, PdfDeclarationShow } from './pdf-native-declaration-source.js';
import { pdfToUnicodeDecoder, type PdfToUnicodeCode, type PdfToUnicodeDecoder } from './pdf-native-tounicode.js';
import { PdfDeclarationPageBudget, PdfNativeRanges, type BoundDeclaration, type PdfGlyphSource, type ToUnicodeSource } from './pdf-native-declaration-reading.js';
import type { ObjectCharacter, PdfiumDeclarationObjects, PdfiumPaint } from './pdfium-engine-objects.js';
import { hasPua } from './symbol-maps.js';
import { type1MathGlyphText } from './pdf-native-type1-encoding.js';
import type { PdfPuaGlyphs } from './pdf-native-pua-glyph.js';
import { cffGlyphAdmission, cffGlyphText, type PdfCffGlyphEvidence } from './pdf-native-embedded-font.js';
import { glyphNameMapping } from './font-glyph-names.js';
import { selectFontPuaCandidate } from './font-pua-policy.js';
import type { PdfGlyphFinding, PdfGlyphFindingDetail } from './pdf-native-glyph-readings.js';
import type { PdfiumCharacter } from './pdfium-engine.js';

const decoders = new WeakMap<PdfDeclarationFont, PdfToUnicodeDecoder | undefined>();

function glyphSource(pageId: string, show: PdfDeclarationShow, objectPath: number[], fontId: string,
  stringIndex: number, code: PdfToUnicodeCode): PdfGlyphSource {
  const string = show.strings[stringIndex]!;
  return { pageId, streamId: show.streamId, invocation: show.invocation, offset: show.offset,
    operator: show.operator, fontName: show.fontName, fontId, objectPath, stringIndex,
    ...(string.streamId && string.streamId !== show.streamId && { operandStreamId: string.streamId }),
    operandRange: [string.range.start, string.range.end], byteRange: [code.byteOffset, code.byteOffset + code.byteLength],
    sourceCode: code.sourceCode, codeCount: 1 };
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

function needsGlyphRecovery(character: { text: string; unicodeMapError?: boolean }): boolean {
  return !!character.unicodeMapError || isInvalidUnicodeTarget(character.text);
}

const isInvalidUnicodeTarget = (text: string) => /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ufffd\p{Cs}]/u.test(text);

function glyphFinding(font: PdfDeclarationFont, code: PdfToUnicodeCode, character: PdfiumCharacter, byte: number,
  glyph: PdfCffGlyphEvidence | undefined): PdfGlyphFindingDetail | undefined {
  const glyphName = glyph?.glyphName ?? font.glyphDifferences?.get(byte) ?? font.cff?.codeToName.get(byte);
  if (code.status === 'mapped') {
    if (isInvalidUnicodeTarget(code.text)) return { reason: 'tounicode-invalid-target', declaredText: code.text };
    if (hasPua(code.text)) return;
    const encodingName = font.forwardEncoding?.differences.get(byte) ?? font.forwardEncoding?.baseNames?.[byte];
    const trustedName = glyph && cffGlyphAdmission(glyph) ? glyph.glyphName : !font.cff ? encodingName : undefined;
    const encodingText = trustedName && (glyph ? cffGlyphText(trustedName) : glyphNameMapping(trustedName)?.text);
    if (trustedName && encodingText && encodingText !== code.text) {
      return { reason: 'tounicode-encoding-disagreement', declaredText: code.text, encodingText, glyphName: trustedName };
    }
    if (!encodingText && font.unverifiedEncoding === 'partial-symbolic-tounicode' && glyphName && /[^\x20-\x7e]/u.test(code.text)
      && glyphNameMapping(glyphName)?.kind === 'agl' && cffGlyphText(glyphName) === code.text) {
      return { reason: 'tounicode-unverified-glyph', declaredText: code.text, glyphName };
    }
    return;
  }
  if (hasPua(character.text) || /[\r\n]/u.test(character.text)) return;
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
  const digest = cff || type1Program ? objects.embeddedFontSha256(object) : undefined;
  const type1 = type1Program && type1Program.sha256 === digest ? type1Program.glyphs : undefined;
  if (!decoders.has(font)) decoders.set(font, pdfToUnicodeDecoder(font));
  const decode = decoders.get(font);
  if (!decode) return false;
  const strings: PdfToUnicodeCode[][] = [];
  let count = 0, complete = true;
  for (const string of show.strings) {
    budget.spend(string.bytes.length);
    const codes = decode(string.bytes);
    if (!codes) return false;
    strings.push(codes);
    count += codes.length;
    if (codes.some(code => code.status !== 'mapped' && code.status !== 'unmapped')) complete = false;
  }
  if (!count) return complete;
  budget.spend(object.glyphs.length);
  const vertical = !!font.encoding && 'name' in font.encoding && font.encoding.name.endsWith('-V');
  const groups = glyphGroups(objects, object, count, vertical);
  if (!groups) return false;

  let index = 0;
  for (const [stringIndex, codes] of strings.entries()) {
    const string = show.strings[stringIndex]!;
    let run: (BoundDeclaration & { kind: 'ToUnicode'; source: ToUnicodeSource }) | undefined;
    for (const code of codes) {
      const group = groups[index++]!;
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
      if (start === undefined && last === undefined) continue;
      if (start === undefined || last === undefined || last - start + 1 !== group.length ||
          group.some((glyph, i) => native.positions.get(glyph.character) !== start + i)) {
        complete = false;
        continue;
      }
      const end = last + 1;
      const privateUseText = code.status === 'mapped' ? code.text : character.text;
      let source: PdfGlyphSource | undefined;
      if (proofCandidates && group.length === 1 && (code.status === 'mapped' || code.status === 'unmapped') && hasPua(privateUseText)) {
        source = glyphSource(objects.source.pageId, show, object.path, font.id, stringIndex, code);
        pua.bind(object, font, character, privateUseText, source);
      }
      const detail = group.length === 1 && glyphFinding(font, code, character, byte, cffGlyph);
      const ordinary = code.status === 'mapped' && group.length === 1 && code.text === character.text
        && !detail && !hasPua(code.text);
      if (code.status === 'mapped' && ordinary && run && run.end === start && run.source.byteRange[1] === code.byteOffset) {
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
