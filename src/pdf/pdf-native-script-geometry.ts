import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';
import { isPdfWhitespace } from './pdf-native-source.js';

type PositionedGlyph = PdfiumCharacter & { bbox: PdfiumBox; horizontalBaseline: number };
export type ScriptKind = 'super' | 'sub';
interface ScriptRun {
  start: number;
  end: number;
  kind: ScriptKind;
  anchor: PositionedGlyph;
}

const baseGlyph = /[\p{L}\p{N})\]）】]/u;
const preScript = /^(?=[+＋\p{Nd}−－-]*\p{Nd})[+＋\p{Nd}−－-]+$/u;
const opening = /^[\p{Ps}\p{Pi}"'\-]$/u;
const scriptText = /^[\p{L}\p{N}\p{M}+＋−–－*∗†‡′″()[\]［］,-]+$/u;
const squareBrackets = /[[\]［］]/u;
const referenceStart = /^(?:\[\p{Nd}+(?:[,−–-]\p{Nd}+)*\]|［\p{Nd}+(?:[,−–-]\p{Nd}+)*］)/u;
const numericReference = new RegExp(`${referenceStart.source}(?: *\\p{Nd}+(?: *[−–－-] *\\p{Nd}+)?)?$`, 'u');

export function positionedScriptGlyph(glyph: PdfiumCharacter | undefined): glyph is PositionedGlyph {
  return Boolean(glyph && !glyph.generated && !isPdfWhitespace(glyph.text)
    && glyph.textRenderMode !== 3 && glyph.textRenderMode !== 7
    && glyph.bbox?.every(Number.isFinite) && glyph.bbox[0] < glyph.bbox[2] && glyph.bbox[1] < glyph.bbox[3]
    && Number.isFinite(glyph.horizontalBaseline) && Number.isFinite(glyph.fontSize) && glyph.fontSize > 0);
}

export function sameScriptBaseline(a: PositionedGlyph, b: PositionedGlyph): boolean {
  const em = Math.min(a.fontSize, b.fontSize);
  return Math.abs(a.fontSize - b.fontSize) <= Math.min(1, em * 0.12)
    && Math.abs(a.horizontalBaseline - b.horizontalBaseline) <= em * 0.06;
}

function classifyScript(glyph: PositionedGlyph, anchor: PositionedGlyph, top: number, bottom: number): ScriptKind | undefined {
  const em = anchor.fontSize;
  if (glyph.fontSize < em * 0.35 || glyph.fontSize > em * 0.80) return;
  const rise = glyph.horizontalBaseline - anchor.horizontalBaseline;
  // Glyph boxes use display coordinates. Text-matrix baselines increase upwards.
  if (rise >= em * 0.14 && rise <= em * 0.95 && bottom - glyph.bbox[3] >= em * 0.08) return 'super';
  const topDrop = glyph.bbox[1] - top;
  const bottomDrop = glyph.bbox[3] - bottom;
  if (rise <= -em * 0.075 && rise >= -em * 0.65
    && (topDrop >= em * 0.15 || topDrop >= em * 0.05 && bottomDrop >= em * 0.18)) return 'sub';
}

function adjacent(left: PositionedGlyph, right: PositionedGlyph, em: number, maxGap: number): boolean {
  const gap = right.bbox[0] - left.bbox[2];
  return gap >= -em * 0.15 && gap <= em * maxGap && right.bbox[0] > left.bbox[0];
}

export function pdfScriptRuns(glyphs: readonly PdfiumCharacter[]): ScriptRun[] {
  const runs: ScriptRun[] = [];
  let previousAnchorIndex = -1;
  for (let start = 0; start < glyphs.length;) {
    const first = glyphs[start]!;
    if (!positionedScriptGlyph(first) || !scriptText.test(first.text)) {
      start++;
      continue;
    }
    let end = start + 1;
    let last = first, representative = first;
    let text = first.text;
    for (; end < glyphs.length; end++) {
      const space = glyphs[end]!;
      const afterSpace = glyphs[end + 1];
      const referenceSpace = space.text === ' ' && referenceStart.test(text)
        && afterSpace && /^[\p{Nd}−–－-]+$/u.test(afterSpace.text);
      const glyph = referenceSpace ? afterSpace : space;
      if (!positionedScriptGlyph(glyph) || !scriptText.test(glyph.text) || !sameScriptBaseline(first, glyph)
        || !adjacent(last, glyph, first.fontSize, 0.5)) break;
      last = glyph;
      if (!baseGlyph.test(representative.text) && baseGlyph.test(glyph.text)) representative = glyph;
      if (referenceSpace) {
        text += space.text;
        end++;
      }
      text += glyph.text;
    }
    const left = glyphs[start - 1], right = glyphs[end];
    const reference = numericReference.test(text);
    if (squareBrackets.test(text) && !reference) {
      start = end;
      continue;
    }
    const previousRun = runs.at(-1);
    let anchor: PositionedGlyph | undefined, anchorIndex = -1;
    if (positionedScriptGlyph(left)) {
      const previousAnchor = previousRun?.end === start && previousRun.anchor;
      if (previousAnchor && adjacent(left, first, previousAnchor.fontSize, 0.45)) {
        anchor = previousAnchor;
        anchorIndex = previousAnchorIndex;
      } else if ((baseGlyph.test(left.text) || reference && /^[.。!?！？]$/u.test(left.text))
        && adjacent(left, first, left.fontSize, 0.60)) {
        anchor = left;
        anchorIndex = start - 1;
      }
    }
    if (!anchor && (!left || isPdfWhitespace(left.text) || opening.test(left.text))
      && preScript.test(text) && positionedScriptGlyph(right) && /\p{L}/u.test(right.text)
      && adjacent(last, right, right.fontSize, 0.45)) {
      anchor = right;
      anchorIndex = end;
    }
    if (anchor && end - start <= 12) {
      let top = anchor.bbox[1], bottom = anchor.bbox[3];
      // Nearby body ink supplies the vertical comparison for short lowercase
      // anchors, whose own outlines need not reach the local cap height.
      for (const index of [anchorIndex - 1, anchorIndex + 1]) {
        const neighbor = glyphs[index];
        if (!positionedScriptGlyph(neighbor) || !baseGlyph.test(neighbor.text) || !sameScriptBaseline(anchor, neighbor)
          || !(index < anchorIndex ? adjacent(neighbor, anchor, anchor.fontSize, 0.3)
            : adjacent(anchor, neighbor, anchor.fontSize, 0.3))) continue;
        top = Math.min(top, neighbor.bbox[1]);
        bottom = Math.max(bottom, neighbor.bbox[3]);
      }
      // A short connecting dash can be drawn slightly higher and smaller
      // than the letters touching it. A charge sits beyond the letter pair.
      if (/^[-–—]$/u.test(text) && positionedScriptGlyph(left) && positionedScriptGlyph(right)
        && /^\p{L}$/u.test(left.text) && /^\p{L}$/u.test(right.text) && sameScriptBaseline(left, right)
        && adjacent(first, right, right.fontSize, .25) && adjacent(left, first, left.fontSize, .25)
        && first.bbox[1] >= top && first.bbox[3] <= bottom) { start = end; continue; }
      const kind = classifyScript(representative, anchor, top, bottom);
      if (kind && classifyScript(first, anchor, top, bottom) === kind && classifyScript(last, anchor, top, bottom) === kind) {
        if (previousRun?.end === start && previousRun.kind === kind && previousRun.anchor === anchor) previousRun.end = end;
        else runs.push({ start, end, kind, anchor });
        previousAnchorIndex = anchorIndex;
      }
    }
    start = end;
  }
  return runs;
}
