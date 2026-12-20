import type { FencePair } from './pdfium-engine-compound.js';
import type { PdfiumBox } from './pdfium-engine.js';
import { figureRuns, type FigureRun } from './pdf-native-figure-labels.js';
import { fractionBounds, validFractions, type FractionLayout } from './pdf-native-fraction-layout.js';
import { maxSpatialChecks } from './pdf-native-policy.js';
import { collectRows, shapeRow, type PositionedRow } from './pdf-native-shape-rows.js';
import { unionPdfLineBounds } from './pdf-native-split-script.js';
import { positionedScriptGlyph } from './pdf-native-script-geometry.js';

type Piece = {
  runs: FigureRun[];
  gaps: ('space' | 'join')[];
  em: number;
  axis: number;
  box: PdfiumBox;
  fractions: FractionLayout[];
  math: boolean;
};

const middle = (b: PdfiumBox) => (b[1] + b[3]) / 2;
const width = (b: PdfiumBox) => b[2] - b[0];
const ink = (p: Piece) => p.runs.map(r => r.text).join('');

// The numerator of a small fraction can end a body run. Split *only*
// at the transition between ink inside and outside a candidate rule.
function split(run: FigureRun, bars: PdfiumBox[]) {
  const cuts = new Set<number>();
  for (const box of bars) {
    if (run.bbox[2] <= box[0] || run.bbox[0] >= box[2] || Math.abs(middle(run.bbox) - middle(box)) > run.em * 1.6) continue;
    let last: boolean | undefined;
    for (const [i, g] of run.glyphs.entries()) {
      if (!positionedScriptGlyph(g)) continue;
      const x = (g.bbox[0] + g.bbox[2]) / 2;
      const hit = x >= box[0] && x <= box[2];
      if (last !== undefined && last !== hit) cuts.add(i);
      last = hit;
    }
  }
  if (!cuts.size || cuts.size > 32) return [run];
  const pieces: FigureRun[] = [];
  let start = 0, offset = run.span[1];
  for (const end of [...cuts, run.glyphs.length].sort((a, b) => a - b)) {
    const glyphs = run.glyphs.slice(start, end);
    const text = glyphs.map(g => g.text).join('');
    const parts = figureRuns(run.span[0], { text, bbox: run.bbox, glyphs }, 1);
    if (!parts?.length) return [run];
    const part = parts[0]!;
    part.span[1] += offset;
    part.span[2] += offset;
    pieces.push(part);
    start = end;
    offset += text.length;
  }
  return pieces;
}

function atom(run: FigureRun, top: number): Piece {
  const { text, em, baseline, bbox } = run;
  const math = !/[\p{Script=Han}\p{Script=Hangul}]/u.test(text) && (/\p{Math}/u.test(text)
    || run.glyphs.some(g => /(?:math|^CM(?:R|MI|SY)\d)/iu.test(g.fontName ?? '')));
  return { runs: [run], gaps: [], math, em, axis: top - baseline - .265 * em, box: bbox, fractions: [] };
}

function combine(a: Piece, b: Piece, gap: 'space' | 'join', subscript = false): Piece {
  const offset = a.runs.length;
  return { ...a, box: unionPdfLineBounds(a.box, b.box), runs: [...a.runs, ...b.runs], gaps: [...a.gaps, gap, ...b.gaps],
    math: a.math || b.math, fractions: a.fractions.concat(b.fractions.map(f => ({ ...f, start: offset + f.start,
      denominator: offset + f.denominator, end: offset + f.end, ...(subscript && f.start === 0 && f.end === b.runs.length && { subscript: true }) }))) };
}

function sameAxis(a: Piece, b: Piece) {
  return Math.abs(a.axis - b.axis) <= Math.max(a.em, b.em) * .16 && Math.min(a.em, b.em) >= .65 * Math.max(a.em, b.em);
}

function operand(pieces: Piece[], bar: PdfiumBox) {
  if (!pieces.length || pieces.length > 6) return;
  pieces.sort((a, b) => a.box[0] - b.box[0]);
  let result = pieces[0]!;
  for (const piece of pieces.slice(1)) {
    const dx = piece.box[0] - result.box[2];
    if (!sameAxis(result, piece) || dx < -.06 * result.em || dx > .60 * result.em) return;
    result = combine(result, piece, dx < .08 * result.em ? 'join' : 'space');
  }
  const { box, em } = result;
  if (Math.abs(box[0] + box[2] - bar[0] - bar[2]) > em * .31 || width(bar) < em * .22 || width(bar) > em * 16
    || width(box) < width(bar) * .16 || box[0] < bar[0] - em * .09 || box[2] > bar[2] + em * .09
    || !/[\p{L}\p{N}]/u.test(ink(result))) return;
  return result;
}

function fraction(pieces: Set<Piece>, bar: PdfiumBox) {
  const above: Piece[] = [], below: Piece[] = [];
  const axis = middle(bar);
  for (const piece of pieces) {
    const { box, em } = piece;
    if (box[2] <= bar[0] || box[0] >= bar[2] || box[1] > bar[3] + .92 * em || box[3] < bar[1] - .92 * em) continue;
    if (!piece.math || Math.abs(piece.axis - axis) > 1.28 * em || Math.abs(piece.axis - axis) < .25 * em) return;
    if (box[3] <= bar[1]) above.push(piece);
    else if (box[1] >= bar[3]) below.push(piece);
    else return;
  }
  const a = operand(above, bar), b = operand(below, bar);
  if (!a || !b || Math.abs(a.em - b.em) > .16 * a.em || Math.abs(a.axis + b.axis - 2 * axis) > (a.fractions.length || b.fractions.length ? .65 : .35) * a.em
    || Math.abs(a.box[3] + b.box[1] - 2 * axis) > .48 * a.em || bar[3] - bar[1] > a.em * .14) return;
  const combined = combine(a, b, 'join');
  combined.axis = axis;
  combined.fractions.push({ start: 0, denominator: a.runs.length, end: combined.runs.length, bar });
  if (combined.runs.length > 64 || !validFractions(combined.fractions, combined.runs.length)
    || !fractionBounds(combined.fractions, combined.runs.map(r => ({ bbox: r.bbox, spans: [r.span] })))) return;
  for (const piece of above.concat(below)) pieces.delete(piece);
  pieces.add(combined);
}

function extend(pieces: Set<Piece>, fraction: Piece, left: boolean, bows: PdfiumBox[]) {
  const near = [...pieces].filter(candidate => {
    if (candidate === fraction || !candidate.math) return false;
    const dx = left ? fraction.box[0] - candidate.box[2] : candidate.box[0] - fraction.box[2];
    const em = Math.max(candidate.em, fraction.em);
    const before = (left ? candidate : fraction).runs.at(-1)!.span;
    const after = (left ? fraction : candidate).runs[0]!.span;
    const adjacent = before[0] === after[0] && after[1] >= before[2] && after[1] <= before[2] + 1;
    if (dx < -.045 * em || dx > 2 * em) return false;
    const l = (left ? candidate : fraction).box[2], r = l + dx;
    const gap = dx - bows.reduce((sum, b) => b[0] >= l - .05 * em && b[2] <= r + .05 * em
      && Math.abs(middle(b) - fraction.axis) < .24 * em ? sum + width(b) : sum, 0);
    if (gap < -.1 * em || gap > (adjacent ? .9 : .6) * em) return false;
    if (sameAxis(fraction, candidate)) return true;
    const rise = (fraction.axis - candidate.axis) / candidate.em;
    return left && dx <= .22 * em && fraction.em <= .82 * candidate.em && fraction.em >= .45 * candidate.em
      && rise >= .24 && rise < .85 && /\p{L}$/u.test(ink(candidate)) && fraction.fractions.some(f => !f.start && f.end === fraction.runs.length);
  });
  if (!near.length) return;
  if (near.length > 1) {
    near.sort((a, b) => left ? b.box[2] - a.box[2] : a.box[0] - b.box[0]);
    if (near.slice(1).some(p => left ? p.box[2] >= near[0]!.box[0] : p.box[0] <= near[0]!.box[2])) return;
  }
  const next = near[0]!;
  const a = left ? next : fraction, b = left ? fraction : next;
  const subscript = !sameAxis(a, b);
  const dx = b.box[0] - a.box[2];
  const gap = subscript || /^[,.)\]]/u.test(ink(b)) || /[(\[]$/u.test(ink(a))
    || dx < .08 * a.em && !a.fractions.length && !b.fractions.length ? 'join' : 'space';
  const combined = combine(a, b, gap, subscript);
  if (combined.runs.length > 64 || combined.fractions.length > 16) return;
  pieces.delete(a);
  pieces.delete(b);
  pieces.add(combined);
  return combined;
}

export function mathRows(runs: FigureRun[], rules: readonly PdfiumBox[], top: number, pairs?: FencePair[]) {
  const bows = pairs?.flat() ?? [];
  const bars = rules.filter(b => b[3] > b[1] && b[3] - b[1] <= 2.5 && width(b) >= 5 * (b[3] - b[1])
    && b[0] >= 0 && b[1] >= 0).sort((a, b) => width(a) - width(b));
  if (!bars.length || bars.length > 128 || runs.reduce((n, r) => n + r.glyphs.length, 0) * bars.length > maxSpatialChecks) return [];
  const parts = runs.flatMap(run => split(run, bars));
  if (parts.length > 512) return [];
  const sources = new Map<number, FigureRun[]>();
  const pieces = new Set<Piece>();
  for (const part of parts) {
    const line = part.span[0];
    if (!sources.has(line)) sources.set(line, []);
    sources.get(line)!.push(part);
    pieces.add(atom(part, top));
  }
  for (const bar of bars) fraction(pieces, bar);
  for (const piece of [...pieces]) {
    if (!piece.fractions.length || !pieces.has(piece)) continue;
    let current = piece;
    for (const left of [true, false]) for (let i = 0; i < 32; i++) {
      const more = extend(pieces, current, left, bows);
      if (!more) break;
      current = more;
    }
  }

  const result: { rows: PositionedRow[]; lines: number[]; withLeftTitle: (title: FigureRun) => PositionedRow }[] = [];
  for (const piece of pieces) {
    const { runs, fractions, gaps, box } = piece;
    if (!fractions.length) continue;
    const rows = [shapeRow('math', [runs], 'space', 'join', { fractions, gaps })];
    // Keep an independent caption only when it is clearly separated
    // and shares a source line consumed by this expression.
    for (const line of new Set(runs.map(r => r.span[0]))) {
      for (const other of sources.get(line)!) {
        if (runs.includes(other) || other.bbox[0] < box[2] + 1.5 * other.em || !/\p{L}/u.test(other.text)
          || Math.abs(middle(other.bbox) - middle(box)) > other.em * .6) continue;
        if ([...pieces].some(p => !p.math && p.runs.length === 1 && p.runs[0] === other)) rows.push(shapeRow('fragment', [[other]], 'space'));
      }
    }
    const lines = collectRows(rows, sources, 1024);
    if (lines) result.push({ rows, lines, withLeftTitle(title) {
      const labeled = combine(atom(title, top), piece, 'space');
      return shapeRow('leftMath', [labeled.runs], 'space', 'join', labeled);
    } });
  }
  return result;
}
