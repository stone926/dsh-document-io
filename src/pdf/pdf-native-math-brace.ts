import { cmapLookup, parseCmapSubtables } from '../font/font-cmap.js';
import { glyphSource, type ActualTextSource, type BoundDeclaration, type PdfGlyphSource } from './pdf-native-declaration-reading.js';
import type { PdfDeclarationShow } from './pdf-native-declaration-source.js';
import type { PdfToUnicodeCode } from './pdf-native-tounicode.js';
import { readPoints } from './pdf-native-truetype-contour.js';
import { trueTypeTables } from './pdf-native-truetype.js';
import type { PdfiumCharacter } from './pdfium-engine.js';
import type { PdfiumDeclarationObjects } from './pdfium-engine-objects.js';

export type BraceEvidence = PdfGlyphSource & {
  shape: 'left-brace' | 'right-brace';
  fontProgramId: string; embeddedFontSha256: string; cmapId: string; glyphId: number; showIndex: number;
  declared: string; units: number; width: number; height: number; y: number; verticalAdvance: number;
  alternate?: ActualTextSource;
};

// A scalable math fence can be painted using a size variant with no Unicode
// cmap entry. Look up the variant's vertical advance in OpenType MATH.
export function verticalAdvances(math: Buffer) {
  if (math.length < 10 || math.readUInt32BE(0) !== 0x10000) return;
  const start = math.readUInt16BE(8);
  if (start < 10 || start + 10 > math.length) return;
  const n = math.readUInt16BE(start + 6), horizontal = math.readUInt16BE(start + 8);
  const end = start + 10 + 2 * (n + horizontal);
  if (end > math.length || n > 1024) return;
  const advances = new Map<number, number>();
  let remaining = 8192;
  for (let i = 0; i < n; i++) {
    const at = start + math.readUInt16BE(start + 10 + 2 * i);
    if (at < end || at + 4 > math.length) return;
    const count = math.readUInt16BE(at + 2);
    if (at + 4 + count * 4 > math.length || (remaining -= count) < 0) return;
    for (let j = 1; j < count; j++) {
      const offset = at + 4 + j * 4;
      const id = math.readUInt16BE(offset);
      advances.set(id, advances.has(id) ? 0 : math.readUInt16BE(offset + 2));
    }
  }
  return advances;
}

// A single closed ribbon with two matching tips on one side and a
// central cusp on the other. Follow both boundaries from bottom to top.
export function braceContour(glyph: Buffer) {
  if (glyph.length < 15 || glyph.readInt16BE(0) !== 1) return;
  const n = glyph.readUInt16BE(10) + 1;
  if (n < 16 || n > 96) return;
  const x = glyph.readInt16BE(2), y = glyph.readInt16BE(4);
  const width = glyph.readInt16BE(6) - x, height = glyph.readInt16BE(8) - y;
  if (width <= 0 || height <= 0 || height < 3 * width) return;
  const points = readPoints(glyph, n);
  if (!points || !points.some(p => !p.on)) return;
  const base = points.findIndex(p => p.on && p.y === y);
  if (base < 0) return;
  const left = points[base]!.x === x + width;
  const at = (i: number) => points[(i + base + n) % n]!;
  const u = (i: number) => left ? (x + width - at(i).x) / width : (at(i).x - x) / width;
  const v = (i: number) => (at(i).y - y) / height;
  const top = points.findIndex(p => p.on && p.y === y + height);
  if (top < 0) return;
  const k = (top - base + n) % n;
  if (u(0) !== 0 || u(k) !== 0 || k < 6 || n - k < 6) return;
  const direction = u(1) === 0 && at(1).on && v(1) <= .06 ? 1 : -1;
  const outer = k - direction;
  if (u(direction) !== 0 || !at(direction).on || v(direction) > .06
    || u(outer) !== 0 || !at(outer).on || v(outer) < .94) return;
  for (let i = 0; i < n; i++) {
    if (u(i) < 0 || u(i) > 1 || v(i) < 0 || v(i) > 1 || (v(i + 1) - v(i)) * (i < k ? 1 : -1) < -.001) return;
  }
  // Cross sections of the control polygon must have exactly two sides.
  const sections = [];
  for (const t of [.08, .2, .36, .5, .64, .8, .92]) {
    const edges: number[] = [];
    for (let i = 0; i < n; i++) {
      if ((v(i) < t) === (v(i + 1) < t)) continue;
      edges.push(u(i) + (u(i + 1) - u(i)) * (t - v(i)) / (v(i + 1) - v(i)));
    }
    if (edges.length !== 2) return;
    const [a, b] = edges.sort((l, r) => l - r) as [number, number];
    if (b - a < .045 || b - a > .46) return;
    if (t === .5 ? b < .98 || a < .55 : a < .08 || b > .9) return;
    sections.push((a + b) / 2);
  }
  for (let i = 0; i < 3; i++) if (Math.abs(sections[i]! - sections[6 - i]!) > .1) return;
  if (sections[1]! < sections[0]! + .08 || sections[1]! < sections[2]! + .02 || sections[3]! < sections[2]! + .15) return;
  return { shape: left ? 'left-brace' : 'right-brace', y, width, height } as const;
}

function program(bytes: Uint8Array) {
  const tables = trueTypeTables(bytes);
  const math = tables?.tables.get(0x4d415448);
  const variants = math && verticalAdvances(math);
  const maps = tables && parseCmapSubtables(tables.cmap, true);
  if (!tables || !maps?.length || !variants?.size) return;
  const { units, glyf, pos, count } = tables;
  return (glyphId: number) => {
    const verticalAdvance = variants.get(glyphId);
    if (!verticalAdvance || glyphId >= count || maps.some(map => cmapLookup(map, glyphId))) return;
    const a = pos(glyphId), b = pos(glyphId + 1);
    if (a >= b || b > glyf.length) return;
    const contour = braceContour(glyf.subarray(a, b));
    if (contour) return { ...contour, units, verticalAdvance };
  };
}

const programs = new WeakMap<Uint8Array, ReturnType<typeof program>>();

export function braceText(proof: BraceEvidence) {
  const { glyphId, declared, sourceCode, units, width, height, verticalAdvance, y, alternate } = proof;
  if (![glyphId, units, width, height, verticalAdvance, y].every(Number.isSafeInteger)
    || glyphId <= 255 || glyphId >= 65535 || glyphId !== Number.parseInt(sourceCode, 16)
    || declared !== String.fromCharCode(glyphId) || !/^\p{L}$/u.test(declared)
    || units < 16 || units > 16384 || width < .15 * units || width > .65 * units
    || height < 1.5 * units || height > 5 * units || height < 3 * width || Math.abs(verticalAdvance - height) > .03 * units
    || Math.abs(y + height / 2 - .25 * units) > .15 * units) return;
  if (alternate && (alternate.pageId !== proof.pageId || alternate.showRange[0] !== proof.showIndex
    || alternate.showRange[1] !== proof.showIndex + 1 || alternate.objectPaths.length !== 1
    || alternate.objectPaths[0]!.join('/') !== proof.objectPath.join('/'))) return;
  return proof.shape === 'left-brace' ? '{' : proof.shape === 'right-brace' ? '}' : undefined;
}

export function bindMathBrace(objects: PdfiumDeclarationObjects, show: PdfDeclarationShow, code: PdfToUnicodeCode,
  character: PdfiumCharacter, start: number, stringIndex: number, alternate?: ActualTextSource): BoundDeclaration | undefined {
  const { font } = show;
  const { bbox, fontSize } = character;
  if (!font?.cidFont || !font.toUnicodeId || show.conditional || code.status !== 'mapped' || code.byteLength !== 2
    || character.generated || !bbox || !fontSize || bbox[3] - bbox[1] < 1.48 * fontSize || character.textRenderMode !== 0
    || character.horizontalBaseline === undefined || character.text !== code.text || code.text.length !== 1
    || code.text.charCodeAt(0) !== Number.parseInt(code.sourceCode, 16) || !/^\p{L}$/u.test(code.text)) return;
  const object = objects.shows[show.index], mapped = font.cidFont.glyphSource(code.sourceCode);
  if (!object || mapped?.encoding !== 'Identity-H' || mapped.cidToGidMap !== 'Identity' || mapped.glyphId !== mapped.cid
    || !objects.usesEmbeddedFont(object)) return;
  const digest = objects.embeddedFontSha256(object);
  if (!digest || digest !== font.cidFont.program()?.sha256) return;
  const bytes = font.cidFont.programBytes();
  if (!bytes) return;
  if (!programs.has(bytes)) programs.set(bytes, program(bytes));
  const fence = programs.get(bytes)?.(mapped.glyphId);
  if (!fence || Math.abs((bbox[2] - bbox[0]) / fontSize - fence.width / fence.units) > .04
    || Math.abs((bbox[3] - bbox[1]) / fontSize - fence.height / fence.units) > .04) return;
  const source: BraceEvidence = { ...glyphSource(objects.source.pageId, show, object.path, font.id, stringIndex, code),
    ...fence, glyphId: mapped.glyphId, declared: code.text, fontProgramId: font.cidFont.programId,
    embeddedFontSha256: digest, cmapId: font.toUnicodeId, showIndex: show.index, ...(alternate && { alternate }) };
  const text = braceText(source);
  if (text) return { kind: 'TrueTypeBrace', text, source, start, end: start + 1 };
}
