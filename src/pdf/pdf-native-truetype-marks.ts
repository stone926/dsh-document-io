import { createHash } from 'node:crypto';
import { macByteCmap, cmapLookup } from '../font/font-cmap.js';
import { PDFArray, type PDFDict, PDFNumber, PDFRawStream, PDFRef } from './pdf-native-declaration-library.js';
import { pdfInteger, pdfName, readObject, resolveObject } from './pdf-native-declaration-objects.js';
import { markContour } from './pdf-native-truetype-contour.js';
import { trueTypeTables } from './pdf-native-truetype.js';
import type { PdfiumCharacter } from './pdfium-engine.js';

export interface TrueTypeMark {
  shape: 'filled-square' | 'filled-circle' | 'raised-comma';
  fontProgramId: string;
  embeddedFontSha256: string;
  glyphId: number;
  family: 'dingbat' | 'math' | 'text';
  units: number;
  x: number; y: number; width: number; height: number; advance: number;
  declared?: string;
}

export function markText(proof: TrueTypeMark) {
  const { x, y, width, height, units, advance, shape, family, declared } = proof;
  if (![x, y, width, height, units, advance].every(Number.isSafeInteger) || units < 16 || units > 16384
    || width <= 0 || height <= 0
    || x < 0 || x + width > advance || advance > 2 * units
    || Math.abs(2 * x + width - advance) > .1 * units) return;
  const w = width / units, center = (y + height / 2) / units;
  if (family === 'text' && shape === 'raised-comma' && declared === undefined && w >= .06 && w <= .18
    && height / units >= .16 && height / units <= .35 && center >= .48 && center <= .78
    && width / height >= .25 && width / height <= .6) return '’';
  if (Math.abs(width - height) > .08 * width) return;
  if (family === 'math') {
    if (declared === undefined && shape === 'filled-circle' && w >= .09 && w <= .18 && center >= .21 && center <= .34) return '⋅';
  } else if (family === 'dingbat' && w >= .35 && w <= .95 && center >= .22 && center <= .52) {
    if (declared !== undefined && !/^[\x21-\x7e]$/u.test(declared)) return;
    if (shape === 'filled-square') return '■';
    if (shape === 'filled-circle') return '●';
  }
}

function outlineProgram(bytes: Uint8Array) {
  const tables = trueTypeTables(bytes);
  const cmap = tables && macByteCmap(tables.cmap);
  if (!tables || !cmap) return;
  const mapping = cmap;
  const { count, units, glyf, pos, advance } = tables;
  const digest = createHash('sha256').update(bytes).digest('hex');
  function shape(code: number) {
    const glyphId = cmapLookup(mapping, code);
    if (!glyphId || glyphId >= count) return;
    const start = pos(glyphId), end = pos(glyphId + 1);
    if (start >= end || end > glyf.length) return;
    const contour = markContour(glyf.subarray(start, end));
    if (contour) return { ...contour, glyphId, units, advance: advance(glyphId) };
  }
  const cache = new Map<number, ReturnType<typeof shape>>();
  return { digest, glyph(code: number) {
    if (!cache.has(code)) cache.set(code, shape(code));
    return cache.get(code);
  } };
}

const programs = new WeakMap<Uint8Array, NonNullable<ReturnType<typeof outlineProgram>> | null>();

// Simple symbolic subsets can have only a Macintosh byte cmap. A character
// code or a font label alone cannot establish the shape printed at a slot.
export function trueTypeMarks(font: PDFDict, descriptor: PDFDict, load: (s: PDFRawStream) => Uint8Array | undefined) {
  const base = pdfName(resolveObject(font, 'BaseFont'));
  if (!base || base !== pdfName(resolveObject(descriptor, 'FontName')) || readObject(font, 'Encoding')
    || readObject(descriptor, 'FontFile') || readObject(descriptor, 'FontFile3')) return;
  const face = base.replace(/^[A-Z]{6}\+/u, '').replace(/[-_ ]/gu, '');
  const family = /^(?:Wingdings[23]?|Webdings|(?:ITC)?ZapfDingbats(?:ITC)?)(?:Regular)?$/iu.test(face) ? 'dingbat'
    : /math(?:regular)?$/iu.test(face) ? 'math' : 'text';
  const first = pdfInteger(resolveObject(font, 'FirstChar')), last = pdfInteger(resolveObject(font, 'LastChar'));
  const widths = resolveObject(font, 'Widths'), ref = readObject(descriptor, 'FontFile2');
  const stream = ref && descriptor.context.lookup(ref);
  if (!(ref instanceof PDFRef) || !(stream instanceof PDFRawStream) || first === undefined || last === undefined
    || first < 0 || first > last || last > 255 || !(widths instanceof PDFArray) || widths.size() !== last - first + 1) return;
  return (code: number, digest: string, character: PdfiumCharacter, declared?: string) => {
    const { bbox, fontSize, textRenderMode } = character;
    if (code < first || code > last || character.generated || !bbox || !fontSize || character.horizontalBaseline === undefined
      || textRenderMode !== 0 || declared !== undefined && family !== 'dingbat') return;
    const metric = widths.lookup(code - first);
    if (!(metric instanceof PDFNumber)) return;
    const bytes = load(stream);
    if (!bytes) return;
    if (!programs.has(bytes)) programs.set(bytes, outlineProgram(bytes) ?? null);
    const program = programs.get(bytes);
    if (program?.digest !== digest) return;
    const glyph = program.glyph(code);
    if (!glyph || Math.abs(glyph.advance * 1000 / glyph.units - metric.asNumber()) > 1
      || Math.abs((bbox[2] - bbox[0]) / fontSize - glyph.width / glyph.units) > .02
      || Math.abs((bbox[3] - bbox[1]) / fontSize - glyph.height / glyph.units) > .02) return;
    const source: TrueTypeMark = { ...glyph, embeddedFontSha256: digest, fontProgramId: ref.toString(), family,
      ...(declared !== undefined && { declared }) };
    const text = markText(source);
    if (text) return { source, text };
  };
}
