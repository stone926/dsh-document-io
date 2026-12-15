import { pdfScriptRuns, positionedScriptGlyph, sameScriptBaseline } from './pdf-native-script-geometry.js';
import { isPdfWhitespace, pdfWhitespaceOnly } from './pdf-native-source.js';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';

export const PDF_SCRIPT_JOIN_RULE = 'rejoin-split-script-line';
export type PdfScriptJoiner = '' | ' ';

export interface PdfScriptLine {
  text: string;
  bbox: PdfiumBox;
  glyphs: readonly PdfiumCharacter[];
}

export function syntheticPdfSpace(): PdfiumCharacter {
  return { text: ' ', generated: true, bbox: null, fontName: undefined, fontSize: 0, unicodeMapError: false };
}

export function unionPdfLineBounds(a: PdfiumBox, b: PdfiumBox): PdfiumBox {
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])];
}

function towardBody(glyphs: readonly PdfiumCharacter[], edge: number, step: -1 | 1, baseline: number, em: number) {
  let extent = step < 0 ? -Infinity : Infinity;
  for (let index = edge; index >= 0 && index < glyphs.length; index += step) {
    const glyph = glyphs[index]!;
    if (pdfWhitespaceOnly(glyph.text)) continue;
    if (!positionedScriptGlyph(glyph)) break;
    if (Math.abs(glyph.horizontalBaseline - baseline) > em * 0.95) break;
    extent = step < 0 ? Math.max(extent, glyph.bbox[2]) : Math.min(extent, glyph.bbox[0]);
  }
  return extent;
}

export function pdfSplitScriptJoiner(left: PdfScriptLine, right: PdfScriptLine,
  horizontalRules: readonly PdfiumBox[]): PdfScriptJoiner | undefined {
  let leftInk = left.glyphs.length - 1;
  while (leftInk >= 0 && pdfWhitespaceOnly(left.glyphs[leftInk]!.text)) leftInk--;
  const rightInk = right.glyphs.findIndex(glyph => !pdfWhitespaceOnly(glyph.text));
  const last = left.glyphs[leftInk], first = right.glyphs[rightInk];
  if (!positionedScriptGlyph(last) || !positionedScriptGlyph(first)) return;
  const minWidth = Math.min(last.bbox[2] - last.bbox[0], first.bbox[2] - first.bbox[0]);
  const gap = first.bbox[0] - last.bbox[2];
  const limit = minWidth * 0.05;
  if (gap < -limit) return;

  // A script run has at most twelve glyphs. Include its immediate anchor and
  // the neighboring body glyphs on either side of the break.
  const before = left.glyphs.slice(Math.max(0, leftInk - 16));
  const after = right.glyphs.slice(0, rightInk + 17);
  const leftEdge = before.length - (left.glyphs.length - leftInk);
  const rightEdge = before.length + rightInk;
  const sample = before.concat(after);
  const edgeRun = (index: number, runs: ReturnType<typeof pdfScriptRuns>) =>
    runs.find(run => run.start <= index && index < run.end);
  // First try a tight join so a postscript can attach across the source break.
  // An existing source space remains present for leading scripts.
  const runs = pdfScriptRuns(sample);
  const leftScript = edgeRun(leftEdge, runs), rightScript = edgeRun(rightEdge, runs);
  const anchor = (leftScript ?? rightScript)?.anchor;
  if (!anchor || gap > anchor.fontSize * 0.65) return;
  // A single source line can contain more than one visual row. Check the
  // local row at each edge for a fold rather than its entire source box.
  const leftMax = towardBody(left.glyphs, leftInk, -1, anchor.horizontalBaseline, anchor.fontSize);
  const rightMin = towardBody(right.glyphs, rightInk, 1, anchor.horizontalBaseline, anchor.fontSize);
  if (leftMax > rightMin + limit) return;
  const body = (glyphs: readonly PdfiumCharacter[]) => glyphs.find(glyph =>
    positionedScriptGlyph(glyph) && sameScriptBaseline(anchor, glyph));
  const leftBody = body(before), rightBody = body(after);
  const scriptOnly = (line: PdfScriptLine, from: number, to: number) => {
    if (to - from !== line.glyphs.length) return false;
    let ink = 0;
    for (let index = from; index < to; index++) {
      const glyph = sample[index]!;
      if (pdfWhitespaceOnly(glyph.text)) continue;
      const run = edgeRun(index, runs);
      if (!run || run.anchor !== anchor || ++ink > 12) return false;
    }
    return ink > 0;
  };
  if ((!leftBody && !scriptOnly(left, 0, before.length))
    || (!rightBody && !scriptOnly(right, before.length, sample.length))
    || !leftBody && !rightBody) return;

  const [localLeft, top, localRight, bottom] = unionPdfLineBounds(last.bbox, first.bbox);
  if (horizontalRules.some(box => {
    const y = (box[1] + box[3]) / 2;
    return box[2] - box[0] > (box[3] - box[1]) * 2.5 && box[0] <= localRight + 1 && box[2] >= localLeft - 1
      && y >= top && y <= bottom;
  })) return;

  if (isPdfWhitespace(left.text.at(-1) ?? '') || isPdfWhitespace(right.text[0] ?? '') || gap < anchor.fontSize * 0.28) return '';
  const anchorAcrossBreak = leftScript?.anchor === first || rightScript?.anchor === last
    || leftScript && rightScript && leftScript.anchor === rightScript.anchor;
  if (anchorAcrossBreak) return '';

  sample.splice(before.length, 0, syntheticPdfSpace());
  const spaced = pdfScriptRuns(sample);
  if (edgeRun(leftEdge, spaced) || edgeRun(rightEdge + 1, spaced)) return ' ';
}
