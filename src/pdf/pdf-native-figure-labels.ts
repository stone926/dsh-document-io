import { hasUnescapedPdfControls } from './pdf-native-diagnostics.js';
import { pdfScriptRuns, positionedScriptGlyph } from './pdf-native-script-geometry.js';
import { pdfWhitespaceOnly } from './pdf-native-source.js';
import { syntheticPdfSpace, unionPdfLineBounds, type PdfScriptLine } from './pdf-native-split-script.js';
import { maxSpatialChecks } from './pdf-native-policy.js';
import type { PdfiumBox, PdfiumCharacter } from './pdfium-engine.js';

export const PDF_FIGURE_GAP = '   ';
export const PDF_FIGURE_LABELS = 'positioned-figure-labels';
type Span = [line: number, start: number, end: number];
export interface PdfFigureLabel { spans: Span[]; bbox: PdfiumBox; fractionBar?: PdfiumBox }

export interface FigureRun extends PdfScriptLine {
  glyphs: PdfiumCharacter[];
  span: Span;
  em: number;
  baseline: number;
}
type Run = FigureRun;
interface Label { parts: Run[]; evidence: PdfFigureLabel }

// Reposition horizontal labels only when the script has a known left-to-right order.
const forwardLabel = /^[\p{Script=Common}\p{Script=Inherited}\p{Script=Latin}\p{Script=Greek}\p{Script=Cyrillic}\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]+$/u;

export function figureRuns(line: number, { glyphs, text }: PdfScriptLine, maxRuns: number) {
  if (hasUnescapedPdfControls(text) || text.includes('\ufeff') || !forwardLabel.test(text)) return;
  const parts: Run[] = [];
  let previousInk = -1, offset = 0;
  let previous: PdfiumCharacter | undefined;
  let run: Run | undefined;
  for (const [i, glyph] of glyphs.entries()) {
    const from = offset;
    offset += glyph.text.length;
    if (pdfWhitespaceOnly(glyph.text)) continue;
    if (!positionedScriptGlyph(glyph) || glyph.unicodeMapError || glyph.isHyphen || glyph.glyphFinding) return;
    const gap = previous?.bbox ? glyph.bbox[0] - previous.bbox[2] : 0;
    const space = glyphs[i - 1];
    if (!run || gap < -run.em * .35 || gap > run.em * (space?.generated && space.text === ' ' ? .56 : 1.15)
      || Math.abs(glyph.horizontalBaseline - run.baseline) > run.em * .8) {
      if (parts.length >= maxRuns) return;
      previousInk = i - 1;
      run = { span: [line, from, offset], text: '', glyphs: [], bbox: glyph.bbox,
        em: glyph.fontSize, baseline: glyph.horizontalBaseline };
      parts.push(run);
    }
    run.span[2] = offset;
    run.bbox = unionPdfLineBounds(run.bbox, glyph.bbox);
    for (let j = previousInk + 1; j <= i; j++) run.glyphs.push(glyphs[j]!);
    previousInk = i;
    previous = glyph;
  }
  if (!parts.length || offset !== text.length) return;
  for (const item of parts) {
    item.text = text.slice(item.span[1], item.span[2]);
    if (item.text !== item.glyphs.map(ch => ch.text).join('')) return;
  }
  return parts;
}

function label(parts: Run[], fractionBar?: PdfiumBox): Label {
  const bbox = parts.map(part => part.bbox).reduce(unionPdfLineBounds);
  const evidence = { spans: parts.map(part => part.span), bbox, ...(fractionBar && { fractionBar }) };
  return { parts, evidence };
}

const digits = /^\d+$/u;
const variable = /^\p{L}$/u;

export function figureJoiners(count: number, fraction: boolean) {
  return fraction ? ['', ' (', '/', ') '] : Array<string>(count).fill('');
}

export function validFractionParts(parts: string[]) {
  return parts.length === 4 && parts[0]!.endsWith('=') && digits.test(parts[1]!)
    && digits.test(parts[2]!) && variable.test(parts[3]!);
}

function fraction(runs: Run[], bar: PdfiumBox) {
  const [left, top, right, bottom] = bar;
  const width = right - left;
  if (width < 5 * (bottom - top) || bottom <= top) return;
  let above: Run | undefined, below: Run | undefined, before: Run | undefined, after: Run | undefined;
  for (const run of runs) {
    const { bbox: [l, t, r, b], em, text } = run;
    if (t > bottom + em * 1.3 || b < top - em * 1.3 || width < .3 * em || width > 2.5 * em) continue;
    if (r < left && left - r <= .65 * em && text.endsWith('=') && t <= bottom && b >= top) {
      if (before) return;
      before = run;
    } else if (l > right && l - right <= .5 * em && variable.test(text) && t <= bottom && b >= top) {
      if (after) return;
      after = run;
    } else if (r > left && l < right) {
      if (!digits.test(text) || Math.abs(l + r - left - right) > em * .25 || l < left || r > right) return;
      if (b < top && top - b < em * .65 && !above) above = run;
      else if (t > bottom && t - bottom < em * .65 && !below) below = run;
      else return;
    }
  }
  if (!above || !below || !before || !after || Math.abs(before.baseline - after.baseline) > before.em * .12
    || Math.abs(above.em - below.em) > before.em * .12 || above.em > before.em * 1.15 || above.em < before.em * .4) return;
  return label([before, above, below, after], bar);
}

function pairScripts(runs: Run[], taken: Set<Run>, labels: Label[]) {
  const singles = runs.filter(run => !taken.has(run) && run.glyphs.length === 1 && /^[\p{L}\p{N}]$/u.test(run.text));
  const pairs = new Map<Run, Run>();
  const conflicting = new Set<Run>();
  const owners = new Set<Run>();
  for (const base of singles) {
    if (!variable.test(base.text)) continue;
    const matches = singles.filter(other => other.span[0] === base.span[0]
      && other.bbox[0] >= base.bbox[2] && other.bbox[0] - base.bbox[2] < base.em * .25
      && pdfScriptRuns([base.glyphs[0]!, other.glyphs[0]!]).some(run => run.start === 1 && run.end === 2));
    for (const other of matches) {
      if (owners.has(other)) conflicting.add(other);
      owners.add(other);
    }
    if (matches.length === 1) pairs.set(base, matches[0]!);
  }
  for (const [base, suffix] of pairs) {
    if (owners.has(base) || conflicting.has(suffix) || pairs.has(suffix)) continue;
    taken.add(base);
    taken.add(suffix);
    labels.push(label([base, suffix]));
  }
}

function assemble(row: Label[]) {
  const glyphs: PdfiumCharacter[] = [];
  for (const [i, entry] of row.entries()) {
    if (i) for (const _ of PDF_FIGURE_GAP) glyphs.push(syntheticPdfSpace());
    const joiners = figureJoiners(entry.parts.length, !!entry.evidence.fractionBar);
    for (const [j, part] of entry.parts.entries()) {
      for (const text of joiners[j]!) glyphs.push({ ...syntheticPdfSpace(), text });
      for (const glyph of part.glyphs) glyphs.push(glyph);
    }
  }
  return { labels: row.map(item => item.evidence), glyphs, text: glyphs.map(g => g.text).join(''),
    bbox: row.map(item => item.evidence.bbox).reduce(unionPdfLineBounds) };
}

export function positionedFigureRows(lines: number[], read: (line: number) => PdfScriptLine | undefined,
  bars: readonly PdfiumBox[]) {
  // A run may be compared with every other run and every candidate rule.
  const maxRuns = Math.floor((Math.sqrt(bars.length ** 2 + 4 * maxSpatialChecks) - bars.length) / 2);
  if (lines.length > maxRuns || lines.some((line, i) => line !== lines[0]! + i)) return;
  const runs: Run[] = [];
  for (const line of lines) {
    const source = read(line);
    const parts = source && figureRuns(line, source, maxRuns - runs.length);
    if (!parts) return;
    runs.push(...parts);
  }
  const labels: Label[] = [];
  const taken = new Set<Run>();
  for (const bar of bars) {
    const match = fraction(runs, bar);
    if (!match) continue;
    if (match.parts.some(part => taken.has(part))) return;
    for (const part of match.parts) taken.add(part);
    labels.push(match);
  }
  pairScripts(runs, taken, labels);
  for (const run of runs) if (!taken.has(run)) labels.push(label([run]));
  if (!taken.size && runs.length === lines.length) return;
  const rows: Label[][] = [];
  labels.sort((a, b) => b.parts[0]!.baseline - a.parts[0]!.baseline);
  for (const item of labels) {
    const current = rows.at(-1);
    const head = current?.[0]?.parts[0], part = item.parts[0]!;
    if (current && head && head.baseline - part.baseline < .45 * Math.min(head.em, part.em)) current.push(item);
    else rows.push([item]);
  }
  if (rows.length < 2) return;
  for (const row of rows) {
    row.sort((a, b) => a.evidence.bbox[0] - b.evidence.bbox[0]);
    if (row.some((entry, i) => i && row[i - 1]!.evidence.bbox[2] > entry.evidence.bbox[0])) return;
  }
  const result: ReturnType<typeof assemble>[] = [];
  for (const row of rows) {
    let begin = 0;
    for (let i = 1; i < row.length; i++) {
      const left = row[i - 1]!, right = row[i]!;
      if (right.evidence.bbox[0] - left.evidence.bbox[2] > 7 * Math.max(left.parts[0]!.em, right.parts[0]!.em)) {
        result.push(assemble(row.slice(begin, i)));
        begin = i;
      }
    }
    result.push(assemble(row.slice(begin)));
  }
  return result;
}
