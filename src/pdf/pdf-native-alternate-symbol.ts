import { cmapLookup, parseCmapSubtables } from '../font/font-cmap.js';
import { symbolFontTable } from '../font/symbol-maps.js';
import type { PdfToUnicodeCode } from './pdf-native-tounicode.js';
import type { PdfDeclarationShow } from './pdf-native-declaration-source.js';
import { glyphSource, type ActualTextSource, type BoundDeclaration, type ToUnicodeSource } from './pdf-native-declaration-reading.js';
import { withoutPdfFontSubset } from './pdfium-engine-font.js';
import type { PdfiumDeclarationObjects, PdfiumPaint } from './pdfium-engine-objects.js';
import { trueTypeTables } from './pdf-native-truetype.js';

export type SymbolAlternative = {
  baseFont: string;
  fontProgramId: string;
  embeddedFontSha256: string;
  glyphId: number;
  showIndex: number;
  text: string;
  source: ActualTextSource;
};

export function equivalentSymbol(source: ToUnicodeSource, alternative: SymbolAlternative) {
  const { text, baseFont, glyphId, showIndex, source: actual } = alternative;
  if (!/^[\uf020-\uf0ff]$/u.test(text) || glyphId < 1 || glyphId > 65534 || source.sourceCode.length !== 4
    || source.codeCount !== 1 || Number.parseInt(source.sourceCode, 16) !== glyphId || actual.pageId !== source.pageId
    || actual.showRange[0] !== showIndex || actual.showRange[1] !== showIndex + 1 || actual.objectPaths.length !== 1
    || actual.objectPaths[0]!.join('/') !== source.objectPath.join('/')) return;
  return symbolFontTable(withoutPdfFontSubset(baseFont))?.bytes.get(text.charCodeAt(0) - 0xf000);
}

function symbolMaps(bytes: Uint8Array) {
  const tables = trueTypeTables(bytes);
  const maps = tables && parseCmapSubtables(tables.cmap, true);
  if (!tables || !maps?.length || !maps.every(map => map.symbol)) return;
  return (code: number, id: number) => id < tables.count && maps.every(map => cmapLookup(map, code) === id)
    && tables.pos(id) < tables.pos(id + 1) && tables.pos(id + 1) <= tables.glyf.length;
}

const programs = new WeakMap<Uint8Array, ReturnType<typeof symbolMaps>>();

// Some structure trees repeat a symbol-font slot as ActualText. The
// source ToUnicode value can stand for it only if both identify the same
// painted glyph and the locked symbol table confirms the reading.
export function alternateSymbol(objects: PdfiumDeclarationObjects, show: PdfDeclarationShow, object: PdfiumPaint,
  code: PdfToUnicodeCode, record: Extract<BoundDeclaration, { kind: 'ActualText' }>): BoundDeclaration | undefined {
  const font = show.font;
  const character = object.glyphs[0]!.character;
  if (!font?.cidFont || !font.toUnicodeId || !font.baseFont || character.fontName !== font.baseFont || show.conditional
    || code.status !== 'mapped' || code.text !== character.text || character.generated || character.unicodeMapError
    || character.textRenderMode !== 0 || !character.bbox || !/^[\uf020-\uf0ff]$/u.test(record.text)) return;
  const mapped = font.cidFont.glyphSource(code.sourceCode);
  if (mapped?.encoding !== 'Identity-H' || mapped.cidToGidMap !== 'Identity' || !objects.usesEmbeddedFont(object)) return;
  const digest = objects.embeddedFontSha256(object);
  if (!digest || digest !== font.cidFont.program()?.sha256) return;
  const bytes = font.cidFont.programBytes();
  if (!bytes) return;
  if (!programs.has(bytes)) programs.set(bytes, symbolMaps(bytes));
  if (!programs.get(bytes)?.(record.text.charCodeAt(0), mapped.glyphId)) return;
  const symbol: SymbolAlternative = { text: record.text, source: record.source, baseFont: font.baseFont, showIndex: show.index,
    glyphId: mapped.glyphId, embeddedFontSha256: digest, fontProgramId: font.cidFont.programId };
  const source = { ...glyphSource(objects.source.pageId, show, object.path, font.id, 0, code), cmapId: font.toUnicodeId, symbol };
  if (equivalentSymbol(source, symbol) === code.text) {
    return { kind: 'ToUnicode', source, text: code.text, start: record.start, end: record.end };
  }
}
