import type { Ptr } from '@embedpdf/engine-runtime';
import { DocumentError } from '../errors.js';
import { isPua } from '../font/symbol-maps.js';
import { pdfiumBaseFont, pdfiumFontEvidence, pdfiumUsesCffProgram } from './pdfium-engine-font.js';
import type { PdfiumFontEvidence } from './pdfium-engine-font.js';
import { addPointer, pdfTextStage } from './pdfium-engine-runtime.js';
import type { PdfiumRuntime } from './pdfium-engine-runtime.js';
import { displayBox, intersectsBox, pageTextGeometry, retainPageCharacters, type PdfiumClip, type PdfiumImageObject } from './pdfium-engine-clip.js';
import { openPdfiumDocumentHandle, pdfiumPageGeometry, type PdfiumBox } from './pdfium-engine-document.js';
import type { PdfFontTrustIssue } from './pdf-native-declaration-objects.js';
import type { PdfDeclarationPage, PdfDeclarationSource } from './pdf-native-declaration-source.js';
import { bindPdfDeclarations, hasGlyphDeclaration } from './pdf-native-declaration-bind.js';
import { structureDeclarationIssues, type PdfLogicalReading } from './pdf-native-declaration-reading.js';
import { PdfiumDeclarationObjects, type PdfiumMaskedPaint } from './pdfium-engine-objects.js';
import type { PdfiumArrowhead, PdfiumVectorPrimitive } from './pdfium-engine-vector.js';
import type { PdfSourcePua } from './pdf-native-pua-evidence.js';
import type { PdfGlyphFinding } from './pdf-native-glyph-readings.js';
import { checkWhiteText } from './pdfium-engine-contrast.js';
import { legacyPdfSymbolByteText } from './pdf-native-source.js';

export type { PdfiumIdentity } from './pdfium-engine-runtime.js';
export type { PdfiumFontEvidence } from './pdfium-engine-font.js';

export type { PdfiumBox } from './pdfium-engine-document.js';
export type { PdfiumImageObject } from './pdfium-engine-clip.js';
export type { PdfFontTrustIssue } from './pdf-native-declaration-objects.js';

export interface PdfiumCharacter {
  text: string;
  bbox: PdfiumBox | null;
  rectangularClip?: PdfiumBox;
  figureFrame?: PdfiumBox;
  fontName: string | undefined;
  fontSize: number;
  fontWeight?: number;
  textRenderMode?: number;
  redText?: boolean;
  whiteText?: true;
  blankPaint?: true;
  underDot?: true;
  unverifiedFontId?: string;
  horizontalBaseline?: number;
  generated: boolean;
  unicodeMapError: boolean;
  isHyphen?: boolean;
  textObjectIndex?: number;
  font?: PdfiumFontEvidence;
  sourcePua?: PdfSourcePua;
  sourceUnicode?: true;
  actualText?: true;
  glyphFinding?: PdfGlyphFinding;
  simpleLockedFontCheck?: true;
  cffGlyphCheck?: true;
}

export interface PdfiumPage extends PdfLogicalReading {
  width: number;
  height: number;
  rotation: number;
  cropTop: number;
  cropBox?: PdfiumBox;
  text: string;
  characters: PdfiumCharacter[];
  filledRules?: PdfiumBox[];
  strokedHorizontalRules?: PdfiumBox[];
  strokedFrames?: PdfiumBox[];
  shortBars?: PdfiumBox[];
  maskedPaints?: PdfiumMaskedPaint[];
  imageObjects?: PdfiumImageObject[];
  vectorPrimitives?: PdfiumVectorPrimitive[];
  shapes?: import('./pdfium-engine-shapes.js').PdfPageShapes;
  smallContours?: PdfiumBox[];
  arrowheads?: PdfiumArrowhead[];
  fontTrustIssues?: PdfFontTrustIssue[];
}

export interface PdfiumDocument {
  pageCount: number;
  hasDeclarationSource?: boolean;
  structure?: PdfDeclarationSource['structure'];
  readPage(page: number, maxCharacters?: number, maxImages?: number): PdfiumPage;
  close(): void;
}

const DEFAULT_PAGE_CHARACTERS = 2_000_000;

function corrupt(message: string, details?: { page?: number; pdfiumError?: number }) {
  return new DocumentError('DOCUMENT_CORRUPT', message, { ...pdfTextStage, ...details });
}

async function readDeclarations(bytes: Uint8Array) {
  return (await import('./pdf-native-declaration-source.js')).openPdfDeclarationSource(bytes);
}

export async function openPdfiumDocument(bytes: Uint8Array, password?: string,
  declarations: typeof readDeclarations | null = readDeclarations): Promise<PdfiumDocument> {
  const document = await openPdfiumDocumentHandle(bytes, pdfTextStage, password);
  try {
    const source = await declarations?.(bytes);
    return {
      pageCount: document.pageCount,
      hasDeclarationSource: source !== undefined,
      structure: source?.pageCount === document.pageCount ? source.structure : undefined,
      readPage(page, maxCharacters, maxImages) {
        return document.withPage(page, handle => readPage(document.runtime, handle, page,
          maxCharacters ?? DEFAULT_PAGE_CHARACTERS,
          source?.pageCount === document.pageCount ? source.readPage(page) : undefined, maxImages));
      },
      close: () => document.close(),
    };
  } catch (error) {
    document.close();
    throw error;
  }
}

function readPage(runtime: PdfiumRuntime, page: Ptr, number: number, maxCharacters: number, declarationSource?: PdfDeclarationPage, maxImages?: number): PdfiumPage {
  const { api } = runtime;
  const source = declarationSource && String(api.EPDFPage_GetObjectNumber(page)) === declarationSource.pageId.split(' ')[0]
    ? declarationSource : undefined;
  const textPage = api.FPDFText_LoadPage(page);
  if (!textPage) throw corrupt('PDFium could not read the selected page text.', { page: number });
  try {
    const count = api.FPDFText_CountChars(textPage);
    if (count < 0) throw corrupt('PDFium could not count the selected page text.', { page: number });
    if (count > maxCharacters) throw new DocumentError('DOCUMENT_TOO_LARGE', 'PDF page exceeds the native text character limit.', {
      ...pdfTextStage, page: number, actual: count, limit: maxCharacters, unit: 'characters',
    });
    const scratch = runtime.alloc(32);
    try {
      const { width, height, rotation, box: crop } = pdfiumPageGeometry(runtime, page, scratch, number, pdfTextStage);
      const rangeText = readText(runtime, textPage, count);
      const visiblePage: PdfiumBox = [0, 0, width, height];
      const objects = source && (source.hasRasterMasks || source.actualText.length
        || source.shows.some(show => hasGlyphDeclaration(show.font) || show.font?.unverifiedEncoding))
        ? new PdfiumDeclarationObjects(runtime, textPage, scratch, source) : undefined;
      const geometry = pageTextGeometry(runtime, page, scratch, crop, rotation, rotation === 0, objects, maxImages);
      objects?.bind(page);
      const characters = readCharacters(runtime, textPage, scratch, crop, rotation, rangeText, count, visiblePage, geometry.clips, objects, geometry.figureObjects);
      if (!rotation && !geometry.imageObjects.some(({ bbox }) => (bbox[2] - bbox[0]) * (bbox[3] - bbox[1]) >= .5 * width * height)) {
        checkWhiteText(runtime, page, width, height, characters);
      }
      objects?.markGlyphEvidenceRequirements();
      const text = characters.map(character => character.text).join('');
      let reading: PdfLogicalReading;
      if (objects) {
        reading = bindPdfDeclarations(objects, characters, text, maxCharacters);
      } else {
        const declarationIssues = source ? structureDeclarationIssues(source)
          : { unboundActualText: 0, unboundTextShows: 0, sourceInspectionUnavailable: true as const };
        reading = declarationIssues ? { declarationIssues } : {};
      }
      const { rules: filledRules, strokedHorizontalRules, frames: strokedFrames, imageObjects, vectorPrimitives, smallContours, arrowheads } = geometry;
      const maskedPaints = objects?.maskedPaints();
      const fontTrustIssues: PdfFontTrustIssue[] = [];
      if (source) {
        const seenFonts = new Set<string>();
        for (const show of source.shows) {
          const font = show.font;
          if (!font?.unverifiedEncoding || seenFonts.has(font.id)) continue;
          seenFonts.add(font.id);
          fontTrustIssues.push({ fontId: font.id, ...(font.baseFont ? { baseFont: font.baseFont } : {}), reason: font.unverifiedEncoding });
        }
      }
      return { width, height, rotation, cropTop: crop[1], cropBox: crop, text, characters, ...(filledRules.length && { filledRules }),
        ...(strokedHorizontalRules.length && { strokedHorizontalRules }),
        ...(strokedFrames.length && { strokedFrames }),
        ...(geometry.shortBars.length && { shortBars: geometry.shortBars }),
        ...(imageObjects.length && { imageObjects }),
        ...((geometry.shapes.frames.length || geometry.shapes.lines.length || geometry.shapes.parentheses?.length
          || geometry.shapes.bars?.length) && { shapes: geometry.shapes }),
        ...(vectorPrimitives.length && { vectorPrimitives }),
        ...(smallContours.length && { smallContours }),
        ...(arrowheads.length && { arrowheads }),
        ...(maskedPaints?.length && { maskedPaints }),
        ...(fontTrustIssues.length && { fontTrustIssues }), ...reading };
    } finally { runtime.free(scratch); }
  } finally { api.FPDFText_ClosePage(textPage); }
}

function readText(runtime: PdfiumRuntime, textPage: Ptr, count: number): string {
  if (count === 0) return '';
  const buffer = runtime.alloc(2 * (count + 1));
  try {
    const units = runtime.api.FPDFText_GetText(textPage, 0, count, buffer);
    if (units < 1 || units > count + 1) throw corrupt('PDFium returned invalid native page text.');
    return Buffer.from(runtime.mem.readBytes(buffer, 2 * (units - 1))).toString('utf16le');
  } finally { runtime.free(buffer); }
}

function characterBox(runtime: PdfiumRuntime, textPage: Ptr, index: number, pointer: Ptr,
  crop: PdfiumBox, rotation: number): PdfiumBox | null {
  if (!runtime.api.FPDFText_GetCharBox(textPage, index, pointer, addPointer(pointer, 8), addPointer(pointer, 16), addPointer(pointer, 24))) return null;
  const box = runtime.view(pointer, 32);
  const left = box.getFloat64(0, true), right = box.getFloat64(8, true);
  const bottom = box.getFloat64(16, true), top = box.getFloat64(24, true);
  if (![left, right, bottom, top].every(Number.isFinite) || left > right || bottom > top) return null;
  return displayBox(left, bottom, right, top, crop, rotation);
}

function readCharacterMetrics(runtime: PdfiumRuntime, textPage: Ptr, index: number, pointer: Ptr, item: PdfiumCharacter): void {
  const size = runtime.api.FPDFText_GetFontSize(textPage, index);
  if (Number.isFinite(size) && size > 0) item.fontSize = size;
  if (!runtime.api.FPDFText_GetMatrix(textPage, index, pointer)) return;
  const matrix = runtime.view(pointer, 24);
  const a = matrix.getFloat32(0, true), b = matrix.getFloat32(4, true);
  const c = matrix.getFloat32(8, true), d = matrix.getFloat32(12, true);
  const baseline = matrix.getFloat32(20, true);
  const scaled = item.fontSize * Math.hypot(c, d);
  if (Number.isFinite(scaled) && scaled > 0) item.fontSize = scaled;
  if (a > 0 && d > 0 && Math.abs(b) <= 1e-5 * a && Math.abs(c) <= 1e-5 * d && Number.isFinite(baseline)) {
    item.horizontalBaseline = baseline;
  }
}

interface IndexedCharacter { text: string; index: number; tailIndex?: number; missingRangeMapping?: boolean }

function* indexedCharacters(runtime: PdfiumRuntime, textPage: Ptr, text: string, count: number): Generator<IndexedCharacter> {
  const { api } = runtime;
  let nativeIndex = 0, offset = 0;
  function* missingBefore(end: number): Generator<IndexedCharacter> {
    while (nativeIndex < end) {
      const index = nativeIndex++;
      if (api.FPDFText_GetTextIndexFromCharIndex(textPage, index) >= 0 || api.FPDFText_IsGenerated(textPage, index) === 1) continue;
      const point = api.FPDFText_GetUnicode(textPage, index);
      yield { text: point > 0 && point <= 0x10ffff ? String.fromCodePoint(point) : '\ufffd', index, missingRangeMapping: true };
    }
  }
  for (const scalar of text) {
    const index = api.FPDFText_GetCharIndexFromTextIndex(textPage, offset);
    if (index > nativeIndex) yield* missingBefore(index);
    if (index >= nativeIndex) nativeIndex = index + 1;
    let tailIndex: number | undefined;
    if (scalar.length === 2) {
      const tail = api.FPDFText_GetCharIndexFromTextIndex(textPage, offset + 1);
      if (tail === nativeIndex && tail < count && api.FPDFText_GetUnicode(textPage, tail) === scalar.charCodeAt(1)) {
        nativeIndex++;
        if (index >= 0 && tail === index + 1) tailIndex = tail;
      }
    }
    yield { text: scalar, index, tailIndex };
    offset += scalar.length;
  }
  yield* missingBefore(count);
}

function hasSourceUnicode(runtime: PdfiumRuntime, textPage: Ptr, object: Ptr, char: string, index: number,
  tail: number | undefined, objects: PdfiumDeclarationObjects | undefined): boolean {
  const { api } = runtime, point = api.FPDFText_GetUnicode(textPage, index);
  if (point === char.codePointAt(0)) return true;
  if (!objects || tail === undefined || point !== char.charCodeAt(0) || api.FPDFText_GetTextObject(textPage, tail) !== object
    || api.FPDFText_IsGenerated(textPage, tail) === 1 || api.FPDFText_HasUnicodeMapError(textPage, tail) === 1) return false;
  const a = objects.origin(index), b = objects.origin(tail);
  return !!a && !!b && a[0] === b[0] && a[1] === b[1];
}

function readCharacters(runtime: PdfiumRuntime, textPage: Ptr, scratch: Ptr, crop: PdfiumBox, rotation: number,
  text: string, count: number, visiblePage: PdfiumBox, clips?: ReadonlyMap<Ptr, PdfiumClip>, objects?: PdfiumDeclarationObjects,
  figureObjects?: ReadonlyMap<Ptr, PdfiumBox>) {
  const { api } = runtime;
  const characters: PdfiumCharacter[] = [];
  const objectIndices = new Map<Ptr, number>();
  const objectRenderModes = new Map<Ptr, number>();
  const textColors = new Map<Ptr, ReturnType<typeof textColor>>();
  const names = new Map<Ptr, string | undefined>();
  const fontEvidence = new Map<Ptr, PdfiumFontEvidence | undefined>();
  const cffPrograms = new Map<Ptr, boolean>();
  const clipped = new Set<PdfiumCharacter>();
  for (const { text: char, index, tailIndex, missingRangeMapping } of indexedCharacters(runtime, textPage, text, count)) {
    const hyphen = index >= 0 && api.FPDFText_IsHyphen(textPage, index) === 1;
    const item: PdfiumCharacter = { text: char, bbox: null, fontName: undefined, fontSize: 0,
      generated: index >= 0 && api.FPDFText_IsGenerated(textPage, index) === 1,
      unicodeMapError: !!missingRangeMapping || index < 0 || api.FPDFText_HasUnicodeMapError(textPage, index) === 1,
      ...(hyphen ? { isHyphen: true } : {}) };
    characters.push(item);
    if (index < 0 || item.generated) continue;
    item.bbox = characterBox(runtime, textPage, index, scratch, crop, rotation);
    const object = api.FPDFText_GetTextObject(textPage, index);
    if (object) objects?.observe(object, item, index);
    const clip = clips?.get(object);
    if (item.bbox && (!intersectsBox(item.bbox, visiblePage) || clip?.box && !intersectsBox(item.bbox, clip.box))) {
      clipped.add(item);
      continue;
    }
    if (clip?.rectangular && clip.box) item.rectangularClip = clip.box;
    if (figureObjects?.size && figureObjects.has(object)) item.figureFrame = figureObjects.get(object);
    readCharacterMetrics(runtime, textPage, index, scratch, item);
    const weight = api.FPDFText_GetFontWeight(textPage, index);
    if (weight > 0) item.fontWeight = weight;
    if (!object) continue;
    if (!objectIndices.has(object)) objectIndices.set(object, objectIndices.size + 1);
    item.textObjectIndex = objectIndices.get(object);
    let renderMode = objectRenderModes.get(object);
    if (renderMode === undefined) {
      renderMode = api.FPDFTextObj_GetTextRenderMode(object);
      objectRenderModes.set(object, renderMode);
    }
    if (renderMode >= 0) item.textRenderMode = renderMode;
    if (renderMode === 0 || renderMode === 2 || renderMode === 4 || renderMode === 6) {
      if (!textColors.has(object)) textColors.set(object, textColor(runtime, object, scratch));
      const color = textColors.get(object);
      if (color === 'red') item.redText = true;
      if (color === 'white' && renderMode === 0) item.whiteText = true;
    }
    const font = api.FPDFTextObj_GetFont(object);
    if (!font) continue;
    if (!names.has(font)) names.set(font, pdfiumBaseFont(runtime, font));
    const name = names.get(font);
    item.fontName = name;
    if (legacyPdfSymbolByteText(item)) {
      if (!cffPrograms.has(font)) cffPrograms.set(font, pdfiumUsesCffProgram(runtime, font));
      if (cffPrograms.get(font)) item.cffGlyphCheck = true;
    }
    if (!name || item.unicodeMapError || !isPua(char) || !hasSourceUnicode(runtime, textPage, object, char, index, tailIndex, objects)) continue;
    if (!fontEvidence.has(font)) fontEvidence.set(font, pdfiumFontEvidence(runtime, textPage, index, font, name));
    item.font = fontEvidence.get(font);
  }
  return retainPageCharacters(characters, clipped);
}

function textColor(runtime: PdfiumRuntime, object: Ptr, scratch: Ptr) {
  if (!runtime.api.FPDFPageObj_GetFillColor(object, scratch, addPointer(scratch, 4), addPointer(scratch, 8), addPointer(scratch, 12))) return false;
  const rgba = runtime.view(scratch, 16);
  const red = rgba.getUint32(0, true), green = rgba.getUint32(4, true), blue = rgba.getUint32(8, true);
  if (rgba.getUint32(12, true) < 224) return;
  if (red >= 128 && red - Math.max(green, blue) >= 90) return 'red';
  if (red === 255 && green === 255 && blue === 255) return 'white';
}
