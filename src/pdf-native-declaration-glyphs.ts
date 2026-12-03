import type { PdfDeclarationFont, PdfDeclarationShow } from './pdf-native-declaration-source.js';
import { pdfToUnicodeDecoder, type PdfToUnicodeCode, type PdfToUnicodeDecoder } from './pdf-native-tounicode.js';
import { PdfDeclarationPageBudget, PdfNativeRanges, type BoundDeclaration, type PdfGlyphSource, type ToUnicodeSource } from './pdf-native-declaration-reading.js';
import type { ObjectCharacter, PdfiumDeclarationObjects, PdfiumPaint } from './pdfium-engine-objects.js';

const decoders = new WeakMap<PdfDeclarationFont, PdfToUnicodeDecoder | undefined>();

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
  records: BoundDeclaration[], budget: PdfDeclarationPageBudget): boolean {
  const object = objects.shows[show.index], font = show.font;
  if (show.conditional || !object || !font) return false;
  const type1 = font.type1 && object.glyphs.some(glyph => glyph.character.unicodeMapError) && objects.usesEmbeddedFont(object)
    ? font.type1.glyphs() : undefined;
  if (!font.toUnicode && !type1) return true;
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
    if (codes.some(code => code.status === 'mapped' || code.status === 'unmapped' && type1?.has(string.bytes[code.byteOffset]!))) mapped = true;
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
      if (code.status !== 'mapped' && !glyph) continue;
      const start = native.positions.get(group[0]!.character), last = native.positions.get(group.at(-1)!.character);
      if (start === undefined && last === undefined) continue;
      if (start === undefined || last === undefined || last - start + 1 !== group.length ||
          group.some((glyph, i) => native.positions.get(glyph.character) !== start + i)) {
        complete = false;
        continue;
      }
      const end = last + 1;
      const ordinary = code.status === 'mapped' && group.length === 1 && code.text === group[0]!.character.text;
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
      const source: PdfGlyphSource = { pageId: objects.source.pageId, streamId: show.streamId, invocation: show.invocation, offset: show.offset,
        operator: show.operator, fontName: show.fontName, fontId: font.id, objectPath: object.path, stringIndex,
        ...(string.streamId && string.streamId !== show.streamId && { operandStreamId: string.streamId }),
        operandRange: [string.range.start, string.range.end], byteRange: [code.byteOffset, code.byteOffset + code.byteLength],
        sourceCode: code.sourceCode, codeCount: 1 };
      if (code.status === 'mapped') {
        const next: BoundDeclaration & { kind: 'ToUnicode' } = { kind: 'ToUnicode', text: code.text, start, end,
          source: { ...source, cmapId: font.toUnicodeId! } };
        if (ordinary) run = next;
        else budget.add(records, next);
      } else if (glyph) {
        budget.add(records, { kind: 'Type1Encoding', text: glyph.text, start, end, source: { ...source,
          fontProgramId: font.type1!.programId, programOffset: glyph.programOffset, glyphName: glyph.name } });
      }
    }
    if (run) budget.add(records, run);
  }
  return complete;
}
