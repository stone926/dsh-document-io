import { glyphSource, type ActualTextSource, type BoundDeclaration, type PdfGlyphSource, type PdfNativeRanges } from './pdf-native-declaration-reading.js';
import type { PdfDeclarationShow } from './pdf-native-declaration-source.js';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import type { PdfiumDeclarationObjects } from './pdfium-engine-objects.js';
import { maxSpatialChecks } from './pdf-native-policy.js';
import { cffGlyphText, type PdfCffGlyphEvidence } from './pdf-native-embedded-font.js';
import { misplacedByteTargets } from './pdf-native-tounicode.js';

type Actual = Extract<BoundDeclaration, { kind: 'ActualText' }>;
export type MarkEvidence = PdfGlyphSource & PdfCffGlyphEvidence & {
  shape: 'filled-circle';
  showIndex: number;
  cmapId: string;
  anchor: number; // UTF-16 offset in the native text
  anchorBox: PdfiumBox;
  markBox: PdfiumBox;
  em: number;
  baselineGap: number;
  alternate?: { source: ActualTextSource; text: string };
};

export function sameMarkScope(mark: MarkEvidence, alternate: ActualTextSource): boolean {
  const [path] = alternate.objectPaths;
  const { location, paintRange, showRange } = alternate;
  return alternate.type === 'marked-content' && alternate.pageId === mark.pageId
    && 'streamId' in location && location.invocation === mark.invocation && location.streamId === mark.streamId
    && location.offset < mark.offset && showRange[0] === mark.showIndex && showRange[1] === mark.showIndex + 1
    && (!paintRange || paintRange.invocation === mark.invocation && paintRange.end === paintRange.start + 1)
    && alternate.objectPaths.length === 1 && path?.length === mark.objectPath.length
    && path.every((part, i) => part === mark.objectPath[i]);
}

const nominalToken = /^[A-Za-z0-9]$/u;
const baseText = /^[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]$/u;
const center = (box: PdfiumBox) => (box[0] + box[2]) / 2;

function roundBox(box: PdfiumBox): boolean {
  const width = box[2] - box[0];
  return width > 0 && Math.abs(box[3] - box[1] - width) <= width * .08;
}

type MarkPosition = Pick<MarkEvidence, 'anchorBox' | 'markBox' | 'em' | 'baselineGap'>;

export function alignedUnderDot(base: string, { anchorBox: a, markBox: m, em, baselineGap }: MarkPosition) {
  const width = m[2] - m[0];
  return baseText.test(base) && em > 0 && a[0] < a[2] && a[1] < a[3]
    && width >= em * .1 && width <= em * .32 && roundBox(m)
    && Math.abs(center(a) - center(m)) <= em * .12 && m[1] > a[3] && m[1] - a[3] <= .8 * em
    && baselineGap >= .35 * em && baselineGap <= .8 * em;
}

// Overlapping columns and duplicated text layers can put two eligible
// characters above the same point. Check the whole page, not just stream order.
const byPage = new WeakMap<PdfNativeRanges, PdfiumCharacter[]>();
function competingBase(native: PdfNativeRanges, mark: PdfiumCharacter, box: PdfiumBox, owner?: PdfiumCharacter) {
  if (native.characters.length > maxSpatialChecks) return true;
  let chars = byPage.get(native);
  if (!chars) {
    chars = native.characters.filter(c => !c.generated && c.bbox && c.horizontalBaseline !== undefined && baseText.test(c.text));
    chars.sort((a, b) => center(a.bbox!) - center(b.bbox!));
    byPage.set(native, chars);
  }
  const x = center(box), radius = 1.2 * (box[2] - box[0]); // 0.12 em / minimum width of 0.1 em
  let lo = 0, hi = chars.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (center(chars[mid]!.bbox!) < x - radius) lo = mid + 1;
    else hi = mid;
  }
  for (let i = lo; i < chars.length && center(chars[i]!.bbox!) <= x + radius; i++) {
    const other = chars[i]!;
    if (i - lo >= 256) return true;
    if (other === owner || !owner && !separateSmallObject(other, mark)) continue;
    if (alignedUnderDot(other.text, { markBox: box, em: other.fontSize, anchorBox: other.bbox!,
      baselineGap: other.horizontalBaseline! - mark.horizontalBaseline! })) return true;
  }
  return false;
}

function separateSmallObject(owner: PdfiumCharacter, mark: PdfiumCharacter) {
  return owner.textObjectIndex !== undefined && mark.textObjectIndex !== undefined
    && owner.textObjectIndex !== mark.textObjectIndex && owner.fontName !== mark.fontName
    && mark.fontSize >= .3 * owner.fontSize && mark.fontSize <= .7 * owner.fontSize;
}

// A glyph can be assigned a digit name even when it is drawn as a mark.
// Geometry alone may veto a proposed letter or digit, never erase it or
// authorize styling. Literal punctuation, bullets and operators are text.
export function possibleMarkPlacement(native: PdfNativeRanges, character: PdfiumCharacter) {
  const box = character.bbox;
  return !!box && character.horizontalBaseline !== undefined && nominalToken.test(character.text)
    && roundBox(box) && competingBase(native, character, box);
}

function continuation(native: PdfNativeRanges, end: number, last: PdfiumCharacter) {
  const { characters } = native;
  const lineBreak = characters[end];
  if (!lineBreak?.generated || !/^[\r\n]$/u.test(lineBreak.text)) return end;
  const lf = characters[end + 1];
  const next = end + (lineBreak.text === '\r' && lf?.generated && lf.text === '\n' ? 2 : 1);
  const following = characters[next];
  if (!following?.bbox || following.generated || following.horizontalBaseline === undefined
    || Math.abs(following.horizontalBaseline - last.horizontalBaseline!) > .08 * last.fontSize
    || Math.abs(following.fontSize - last.fontSize) > .1 * last.fontSize) return end;
  const gap = following.bbox[0] - last.bbox![2];
  return gap >= -.1 * last.fontSize && gap < .65 * last.fontSize ? next : end;
}

// A failed character lookup alone is never sufficient to consume text.
// Require the independently bound font program, a dedicated circular glyph,
// and a separate overprint under the immediately preceding base characters.
export function bindUnderDots(objects: PdfiumDeclarationObjects, show: PdfDeclarationShow,
  native: PdfNativeRanges, alternate?: Actual) {
  const font = show.font, cff = font?.cff, paint = objects.shows[show.index];
  if (!font || !cff?.roundMarkId || show.conditional || !paint?.fullyVisible || !objects.usesEmbeddedFont(paint)
    || !font.forwardEncoding?.explicitBase || font.glyphDifferences?.size || font.unverifiedEncoding || !font.toUnicodeId
    || show.strings.length > 64) return;
  const target = misplacedByteTargets(font.toUnicode);
  if (!target) return;
  const digest = objects.embeddedFontSha256(paint);
  if (!digest) return;
  const glyphs: (PdfGlyphSource & PdfCffGlyphEvidence)[] = [];
  for (const [stringIndex, { bytes }] of show.strings.entries()) {
    if (glyphs.length + bytes.length > 64) return;
    for (const [byteOffset, byte] of bytes.entries()) {
      const result = cff.resolveGlyph(byte, digest);
      if (result.kind !== 'glyph' || result.evidence.cffEncoding !== 'pdf-base' || result.evidence.cffGlyphId !== cff.roundMarkId) return;
      const nominal = cffGlyphText(result.evidence.glyphName);
      // Preserve literal punctuation, bullets and mathematical dots, even
      // when an unusually small text font contains only one such shape.
      if (!nominal || !nominalToken.test(nominal) || nominal.charCodeAt(0) !== byte || target(byte) !== nominal) return;
      const code = { byteOffset, byteLength: 1, sourceCode: byte.toString(16).toUpperCase().padStart(2, '0') };
      glyphs.push({ ...glyphSource(objects.source.pageId, show, paint.path, font.id, stringIndex, code), ...result.evidence });
    }
  }
  const drawn = paint.glyphs;
  if (!glyphs.length || !drawn.length || drawn.length > 64) return;
  const first = native.positions.get(drawn[0]!.character), last = native.positions.get(drawn.at(-1)!.character);
  if (first === undefined || last === undefined || last - first >= 128) return;
  const nominal = cffGlyphText(glyphs[0]!.glyphName)!;
  // Preserve real alternate descriptions. Only a repeated nominal value
  // for a single, verified non-text mark is recorded as conflicting evidence.
  if (alternate ? glyphs.length !== 1 || alternate.start !== first || alternate.end !== last + 1
    || drawn.length < 2 || last + 1 - first !== drawn.length || alternate.text !== nominal.repeat(drawn.length) : drawn.length !== glyphs.length) return;
  if (!drawn.every(({ character: c }) => c.text === nominal && c.bbox && c.textRenderMode === 0
    && !c.generated && !c.rectangularClip && c.textObjectIndex !== undefined && c.horizontalBaseline !== undefined && c.fontSize > 0)) return;

  if (alternate) {
    // PDFium divides the ink box of a single glyph across the replacement
    // characters. They must cover that box once, in order, on one baseline.
    const firstPart = drawn[0]!.character;
    for (const [i, { character: c }] of drawn.entries()) {
      const box = c.bbox!;
      if (native.positions.get(c) !== first + i || c.horizontalBaseline !== firstPart.horizontalBaseline
        || c.textObjectIndex !== firstPart.textObjectIndex || box[0] >= box[2]
        || box[1] !== firstPart.bbox![1] || box[3] !== firstPart.bbox![3]
        || i && Math.abs(box[0] - drawn[i - 1]!.character.bbox![2]) > .001 * firstPart.fontSize) return;
    }
  }

  const chars = native.characters;
  let before = first;
  if (chars[before - 1]?.text === ' ') before--;
  const ownerStart = before - glyphs.length;
  if (ownerStart < 0) return;
  const owners = chars.slice(ownerStart, before);
  const records: BoundDeclaration[] = [];
  for (const [i, glyph] of glyphs.entries()) {
    const owner = owners[i]!, mark = drawn[i]!.character;
    if (!owner.bbox || owner.horizontalBaseline === undefined || owner.generated || owner.textRenderMode !== 0
      || owner.unicodeMapError || owner.rectangularClip || owner.unverifiedFontId || !separateSmallObject(owner, mark)) return;
    if (i && (owner.bbox[0] < owners[i - 1]!.bbox![2] - .1 * owner.fontSize
      || Math.abs(owners[0]!.horizontalBaseline! - owner.horizontalBaseline) > .1 * owner.fontSize)) return;
    const box = mark.bbox!;
    const source: MarkEvidence = {
      ...glyph, shape: 'filled-circle', showIndex: show.index, cmapId: font.toUnicodeId,
      anchor: native.offsets[ownerStart + i]!, anchorBox: owner.bbox,
      markBox: alternate ? [box[0], box[1], drawn.at(-1)!.character.bbox![2], box[3]] : box,
      em: owner.fontSize, baselineGap: owner.horizontalBaseline - mark.horizontalBaseline!,
      ...(alternate && { alternate: { text: alternate.text, source: alternate.source } }),
    };
    if (alternate && !sameMarkScope(source, alternate.source)) return;
    if (!alignedUnderDot(owner.text, source) || competingBase(native, mark, source.markBox, owner)) return;
    const at = native.positions.get(mark);
    if (at === undefined) return;
    let start = at;
    if (!i && before < first && chars[before]!.generated) start = before;
    let end = alternate ? last + 1 : at + 1;
    if (i + 1 < glyphs.length) {
      const next = native.positions.get(drawn[i + 1]!.character);
      if (next === undefined || next < end || next - end > 1) return;
      if (next > end && (!chars[end]!.generated || chars[end]!.text !== ' ')) return;
      end = next;
    } else end = continuation(native, end, owner);
    records.push({ kind: 'EmphasisMark', source, start, end, text: '' });
  }
  return { records, owners };
}
