import type { PdfDeclarationFont, PdfDeclarationShow } from './pdf-native-declaration-source.js';
import { pdfToUnicodeDecoder, type PdfToUnicodeCode, type PdfToUnicodeDecoder } from './pdf-native-tounicode.js';
import { PdfDeclarationPageBudget, PdfNativeRanges, type BoundDeclaration, type PdfGlyphSource, type ToUnicodeSource } from './pdf-native-declaration-reading.js';
import type { ObjectCharacter, PdfiumDeclarationObjects, PdfiumPaint } from './pdfium-engine-objects.js';
import { isPuaCode, hasPua } from './symbol-maps.js';
import type { PdfiumCharacter } from './pdfium-engine.js';
import type { PdfSourcePua } from './pdf-native-embedded-font.js';
import { type1MathGlyphText } from './pdf-native-type1-encoding.js';
import { simpleLockedMappingRejection } from './pdf-native-simple-font.js';

const decoders = new WeakMap<PdfDeclarationFont, PdfToUnicodeDecoder | undefined>();

function sourcePuaEvidence(objects: PdfiumDeclarationObjects, object: PdfiumPaint, font: PdfDeclarationFont,
  character: PdfiumCharacter, privateUseText: string, source: PdfGlyphSource): PdfSourcePua | undefined {
  const point = privateUseText.codePointAt(0);
  if (!font.baseFont || !character.fontName || !character.textObjectIndex || point === undefined
      || !isPuaCode(point) || privateUseText.length !== (point > 0xffff ? 2 : 1)) return;
  const common = { source, sourceText: privateUseText, sourceFont: font.baseFont, baseFont: character.fontName };
  if (font.simpleEncoding && character.font && source.sourceCode.length === 2) {
    const reason = simpleLockedMappingRejection(font.simpleEncoding, source.sourceCode, point, character.font.embedded);
    if (reason) return { sourceText: privateUseText, reason };
  }
  if (font.cidFont) {
    const glyph = font.cidFont.glyphSource(source.sourceCode);
    if (!glyph) return;
    const program = font.cidFont.program();
    if (!program || program.sha256 !== objects.embeddedFontSha256(object)) return;
    if (!glyph.glyphId) return { sourceText: privateUseText, reason: 'embedded-font-notdef' };
    if (!program.resolve) return;
    const glyphSymbolByte = program.resolve.symbolByteByGlyphId(glyph.glyphId);
    const result = program.resolve.byGlyphId(glyph.glyphId);
    if (result) return { ...common, ...glyph, basis: result.basis, decoded: result.text,
      glyphSymbolByte,
      ...(result.glyphName && { glyphName: result.glyphName }), fontProgramId: font.cidFont.programId, embeddedFontSha256: program.sha256 };
    if (program.resolve.hasGlyphConflict(glyph.glyphId)) return { sourceText: privateUseText, reason: 'conflicting-embedded-glyph-evidence' };
    if (glyphSymbolByte !== undefined) return { sourceText: privateUseText, glyphSymbolByte };
  } else if (font.type1 && source.sourceCode.length === 2) {
    const program = font.type1.program();
    const glyph = program?.glyphs.get(Number.parseInt(source.sourceCode, 16));
    if (program && glyph && program.sha256 === objects.embeddedFontSha256(object)) return { ...common, basis: 'glyph-name',
      decoded: glyph.text, glyphName: glyph.name, programOffset: glyph.programOffset, fontProgramId: font.type1.programId,
      embeddedFontSha256: program.sha256 };
  }
  if (character.simpleLockedFontCheck) return { sourceText: privateUseText, verifiedSimpleFont: true };
}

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

export function bindFontGlyphs(objects: PdfiumDeclarationObjects, show: PdfDeclarationShow, native: PdfNativeRanges,
  records: BoundDeclaration[], sourcePua: Map<PdfiumCharacter, PdfSourcePua>, budget: PdfDeclarationPageBudget): boolean {
  const object = objects.shows[show.index], font = show.font;
  if (show.conditional || !object || !font) return false;
  const type1 = font.type1 && object.glyphs.some(glyph => glyph.character.unicodeMapError) && objects.usesEmbeddedFont(object)
    ? font.type1.program()?.glyphs : undefined;
  const proofCandidates = !!(font.cidFont || font.type1 || font.simpleEncoding);
  const nativePua = proofCandidates && object.glyphs.some(glyph => hasPua(glyph.character.text));
  if (!font.toUnicode && !type1 && !nativePua) return true;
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
    if (codes.some(code => code.status === 'mapped' || code.status === 'unmapped' && (nativePua || type1?.has(string.bytes[code.byteOffset]!)))) mapped = true;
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
      const glyph = code.status === 'unmapped' && code.byteLength === 1 && group.length === 1 && group[0]!.character.unicodeMapError
        ? type1?.get(string.bytes[code.byteOffset]!) : undefined;
      const legacyType1 = glyph && type1MathGlyphText(glyph.name);
      if (code.status !== 'mapped' && !legacyType1 && !(nativePua && code.status === 'unmapped')) continue;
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
        proof = sourcePuaEvidence(objects, object, font, character, privateUseText, source);
        if (proof) {
          budget.spend(JSON.stringify(proof).length);
          sourcePua.set(character, proof);
        }
      }
      const ordinary = code.status === 'mapped' && group.length === 1 && code.text === character.text && !(proof && 'decoded' in proof);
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
      } else if (glyph && legacyType1 && !sourcePua.has(character)) {
        budget.add(records, { kind: 'Type1Encoding', text: glyph.text, start, end, source: { ...source,
          fontProgramId: font.type1!.programId, programOffset: glyph.programOffset, glyphName: glyph.name } });
      }
    }
    if (run) budget.add(records, run);
  }
  return complete;
}
