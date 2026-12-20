import type { PdfiumBox } from './pdfium-engine.js';
import { leftAnnotation } from './pdf-native-levels.js';
import { mathRows } from './pdf-native-math-rows.js';
import { columnDiagrams, type DiagramOrder } from './pdf-native-column-diagrams.js';
import type { PdfLayout } from './pdf-native-layout.js';
import type { PdfScriptLine } from './pdf-native-split-script.js';
import { figureRuns, type FigureRun } from './pdf-native-figure-labels.js';
import { arrayLines } from './pdf-native-array-lines.js';
import { textTrees } from './pdf-native-text-tree.js';
import { connectedRows } from './pdf-native-shape-graph.js';
import { collectRows, shapeRow, type PositionedRow } from './pdf-native-shape-rows.js';

// Separate math text objects at the same baseline can contain just one
// operator, operand or punctuation mark.
function caseGaps(band: FigureRun[], column = -1) {
  return band.slice(1).map((r, i) => {
    if (i + 1 === column) return 'column';
    const prev = band[i]!;
    return /^[/,.，]/u.test(r.text) || prev.text.endsWith('/') || r.bbox[0] - prev.bbox[2] <= .12 * r.em ? 'join' : 'space';
  });
}

// Aligned rows to the right of one tall brace. Keep each condition in
// its own column and retain the brace as the start of the definition.
function cases(runs: FigureRun[]) {
  const output: PositionedRow[][] = [];
  for (const run of runs) {
    const glyph = run.glyphs.at(-1);
    if (!glyph?.bbox || !/(?:= *|^)\{$/u.test(run.text) || glyph.bbox[3] - glyph.bbox[1] < run.em * 1.65) continue;
    const [, top, right, bottom] = glyph.bbox;
    const rows = runs.filter(r => r.bbox[0] >= right - .05 * run.em && r.bbox[1] >= top - .08 * run.em
      && r.bbox[3] <= bottom + .08 * run.em && Math.abs(r.em - run.em) < run.em * .2).sort((a, b) => b.baseline - a.baseline);
    if (rows.length < 4 || rows.length > 48) continue;
    const bands: FigureRun[][] = [];
    for (const part of rows) {
      const prior = bands.at(-1);
      if (prior && Math.abs(prior[0]!.baseline - part.baseline) <= run.em * .1) prior.push(part);
      else bands.push([part]);
    }
    if (bands.length < 2 || bands.length > 12 || bands.some(b => b.length < 2)) continue;
    for (const band of bands) band.sort((a, b) => a.bbox[0] - b.bbox[0]);
    const head = runs.filter(r => r.bbox[2] <= right && Math.abs(r.baseline - run.baseline) <= run.em * .1
      && (r === run || r.span[0] === run.span[0] || r.glyphs.some(g => /math/iu.test(g.fontName ?? ''))
        || /^[⚫●•]$/u.test(r.text))).sort((a, b) => a.bbox[0] - b.bbox[0]);
    const x = bands[0]![0]!.bbox[0];
    const candidates = bands[0]!.slice(1).map(r => r.bbox[0]).map(pos => bands.map(band => {
      return band.findIndex((r, i) => i > 0 && Math.abs(r.bbox[0] - pos) <= .25 * run.em
        && r.bbox[0] - band[i - 1]!.bbox[2] >= .75 * run.em);
    })).filter(columns => columns.every(i => i > 0));
    if (head.at(-1) !== run || !/= *\{$/u.test(head.map(r => r.text).join('')) || candidates.length !== 1
      || head.some((r, i) => i && (r.bbox[0] - head[i - 1]!.bbox[2] > run.em || r.bbox[0] < head[i - 1]!.bbox[2]))
      || x - right > .4 * run.em || bands[0]![0]!.bbox[1] - top > run.em * .6 || bottom - bands.at(-1)![0]!.bbox[3] > run.em * .6
      || bands.some((band, i) => Math.abs(band[0]!.bbox[0] - x) > .25 * run.em
        || band.some((r, k) => k && r.bbox[0] <= band[k - 1]!.bbox[2])
        || i && band[0]!.bbox[1] <= bands[i - 1]![0]!.bbox[3])) continue;
    output.push([shapeRow('fragment', [head], 'space', 'space', { gaps: caseGaps(head) }),
      ...bands.map((band, i) => shapeRow('row', [band], 'space', 'space', { gaps: caseGaps(band, candidates[0]![i]) }))]);
  }
  return output;
}

export function diagramReading(layout: PdfLayout, read: (n: number) => PdfScriptLine | undefined, width: number,
  tableRange?: [number, number], repeatedPageLine?: number, bars: readonly PdfiumBox[] = [], top?: number): DiagramOrder | undefined {
  const { shapes = { frames: [], lines: [] }, pageSize, order } = layout;
  const rules = shapes.bars?.length ? [...bars, ...shapes.bars] : bars;
  if (!pageSize || layout.panels || layout.printedRows || shapes.overflow
    || !shapes.lines.length && (!rules.length || top === undefined) || order.length > 512) return;
  const runs: FigureRun[] = [];
  const sources = new Map<number, FigureRun[]>();
  for (const line of order) {
    const source = read(line);
    if (!source || source.text.length > 256) continue;
    const parts = figureRuns(line, source, 128);
    if (!parts) continue;
    if (runs.length + parts.length > 512) return;
    runs.push(...parts);
    sources.set(line, parts);
  }
  const plan = new Map<number, PositionedRow[]>();
  const candidates = connectedRows(shapes, runs, pageSize);
  const tiles = arrayLines(shapes, runs);
  if (tiles) candidates.push(tiles);
  candidates.push(...textTrees(shapes, runs), ...cases(runs));
  let levels: PositionedRow[] | undefined;
  for (const rows of candidates) {
    const owned = collectRows(rows, sources, width);
    if (!owned || owned.some(n => plan.has(n))) continue;
    if (rows[0]?.layout?.kind === 'levels') levels = rows;
    const anchor = order.find(n => owned.includes(n))!;
    for (const line of owned) plan.set(line, line === anchor ? rows : []);
  }
  if (top !== undefined && rules.length) for (const { rows, lines, withLeftTitle } of mathRows(runs, rules, top, shapes.parentheses)) {
    if (lines.some(n => plan.has(n))) continue;
    if (levels && rows.length === 1) {
      const title = leftAnnotation(levels, runs, rows[0]!, lines);
      if (title && !plan.has(title.span[0]) && sources.get(title.span[0])?.length === 1) {
        levels.push(withLeftTitle(title));
        for (const n of [...lines, title.span[0]]) plan.set(n, []);
        continue;
      }
    }
    const anchor = order.find(n => lines.includes(n))!;
    for (const line of lines) plan.set(line, line === anchor ? rows : []);
  }
  if (!plan.size) return !repeatedPageLine && !tableRange && shapes.lines.length ? columnDiagrams(layout, sources, width) : undefined;
  const projected: (number | PositionedRow[])[] = [];
  for (const id of order) {
    const grouped = plan.get(id);
    if (!grouped) projected.push(id);
    else if (grouped.length) projected.push(grouped);
  }
  return projected;
}
