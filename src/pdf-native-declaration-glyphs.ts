import type { PdfDeclarationFont, PdfDeclarationShow } from './pdf-native-declaration-source.js';
import { pdfToUnicodeDecoder, type PdfToUnicodeCode, type PdfToUnicodeDecoder } from './pdf-native-tounicode.js';
import { PdfDeclarationPageBudget, PdfNativeRanges, type BoundDeclaration, type PdfGlyphSource, type ToUnicodeSource } from './pdf-native-declaration-reading.js';
import type { ObjectCharacter, PdfiumDeclarationObjects, PdfiumPaint } from './pdfium-engine-objects.js';
import { hasPua } from './symbol-maps.js';
import type { PdfSourcePua } from './pdf-native-pua-evidence.js';
import { type1MathGlyphText } from './pdf-native-type1-encoding.js';
import type { PdfPuaGlyphs } from './pdf-native-pua-glyph.js';
import { cffGlyphText } from './pdf-native-embedded-font.js';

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
  if (character.unicodeMapError) return true;
  if (character.text.length !== 1) return false;
  const code = character.text.charCodeAt(0);
  return code <= 0x1f && code !== 9 && code !== 10 && code !== 13;
}

export function bindFontGlyphs(objects: PdfiumDeclarationObjects, show: PdfDeclarationShow, native: PdfNativeRanges,
  records: BoundDeclaration[], pua: PdfPuaGlyphs, budget: PdfDeclarationPageBudget): boolean {
  const object = objects.shows[show.index], font = show.font;
  if (show.conditional || !object || !font) return false;
  const needsRecovery = (font.type1 || font.cff) && object.glyphs.some(glyph => needsGlyphRecovery(glyph.character));
  const type1 = font.type1 && needsRecovery && objects.usesEmbeddedFont(object)
    ? font.type1.program()?.glyphs : undefined;
  const cff = !font.unverifiedEncoding ? font.cff : undefined;
  const cffDigest = cff && needsRecovery ? objects.embeddedFontSha256(object) : undefined;
  const proofCandidates = !!(font.cidFont || font.type1 || font.simpleEncoding || font.cff);
  const nativePua = proofCandidates && object.glyphs.some(glyph => hasPua(glyph.character.text));
  if (!font.toUnicode && !type1 && !cffDigest && !nativePua) return true;
  if (!decoders.has(font)) decoders.set(font, pdfToUnicodeDecoder(font));
  const decode = decoders.get(font);
  if (!decode) return false;
  const strings: PdfToUnicodeCode[][] = [];
  let count = 0, mapped = false, complete = true;
  for (const string of show.strings) {
    budget.spend(string.bytes.length);
    const codes = decode(string.bytes);
    if (!codes) return false;
    strings.push(codes);
    count += codes.length;
    if (codes.some(code => code.status === 'mapped' || code.status === 'unmapped' &&
      (nativePua || type1?.has(string.bytes[code.byteOffset]!) || cffDigest && cff?.codeToName.has(string.bytes[code.byteOffset]!)))) mapped = true;
    if (codes.some(code => code.status !== 'mapped' && code.status !== 'unmapped')) complete = false;
  }
  if (!mapped) return complete;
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
      const recover = code.status === 'unmapped' && code.byteLength === 1 && group.length === 1 && needsGlyphRecovery(group[0]!.character);
      const byte = string.bytes[code.byteOffset]!;
      const glyph = recover ? type1?.get(byte) : undefined;
      const legacyType1 = glyph && type1MathGlyphText(glyph.name);
      const cffResolution = recover && cffDigest && !hasPua(group[0]!.character.text) ? cff?.resolveGlyph(byte, cffDigest) : undefined;
      const cffGlyph = cffResolution?.kind === 'glyph' ? cffResolution.evidence : undefined;
      const cffText = cffGlyph && cffGlyphText(cffGlyph.glyphName);
      if (code.status !== 'mapped' && !legacyType1 && !cffText && !(nativePua && code.status === 'unmapped')) continue;
      const start = native.positions.get(group[0]!.character), last = native.positions.get(group.at(-1)!.character);
      if (start === undefined && last === undefined) continue;
      if (start === undefined || last === undefined || last - start + 1 !== group.length ||
          group.some((glyph, i) => native.positions.get(glyph.character) !== start + i)) {
        complete = false;
        continue;
      }
      const end = last + 1;
      const character = group[0]!.character;
      const privateUseText = code.status === 'mapped' ? code.text : character.text;
      let source: PdfGlyphSource | undefined;
      let proof: PdfSourcePua | undefined;
      if (proofCandidates && group.length === 1 && hasPua(privateUseText)) {
        source = glyphSource(objects.source.pageId, show, object.path, font.id, stringIndex, code);
        proof = pua.bind(object, font, character, privateUseText, source);
      }
      const ordinary = code.status === 'mapped' && group.length === 1 && code.text === character.text
        && !(proof && 'candidates' in proof && proof.candidates.length);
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
      source ??= glyphSource(objects.source.pageId, show, object.path, font.id, stringIndex, code);
      if (code.status === 'mapped') {
        const next: BoundDeclaration & { kind: 'ToUnicode' } = { kind: 'ToUnicode', text: code.text, start, end,
          source: { ...source, cmapId: font.toUnicodeId! } };
        if (ordinary) run = next;
        else budget.add(records, next);
      } else if (glyph && legacyType1 && !pua.positions.has(character)) {
        budget.add(records, { kind: 'Type1Encoding', text: glyph.text, start, end, source: { ...source,
          fontProgramId: font.type1!.programId, programOffset: glyph.programOffset, glyphName: glyph.name } });
      } else if (cffGlyph && cffText) {
        budget.add(records, { kind: 'CffEncoding', text: cffText, start, end, source: { ...source, ...cffGlyph } });
      }
    }
    if (run) budget.add(records, run);
  }
  return complete;
}
