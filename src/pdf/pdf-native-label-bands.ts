import type { PdfiumBox } from './pdfium-engine.js';
import type { FigureRun } from './pdf-native-figure-labels.js';
import { shapeRow, type PositionedRow, type ShapeRowLayout, type LabelPlace } from './pdf-native-shape-rows.js';

export interface PositionedUnit { line: number; box: PdfiumBox; runs?: FigureRun[]; split?: boolean }
type Part = number | PositionedRow[];
type Gap = ShapeRowLayout['gaps'][number];

const byX = (a: FigureRun, b: FigureRun) => a.bbox[0] - b.bbox[0];
function rowsOf(runs: FigureRun[], tolerance: number) {
  const rows: FigureRun[][] = [];
  for (const run of [...runs].sort((a, b) => b.baseline - a.baseline || byX(a, b))) {
    const row = rows.at(-1), first = row?.[0];
    if (row && first && first.baseline - run.baseline <= tolerance * Math.min(run.em, first.em)) row.push(run);
    else rows.push([run]);
  }
  return rows.map(row => row.sort(byX));
}

function aligned(rows: FigureRun[][]) {
  const first = rows[0]!;
  if (rows.length < 3 || first.length < 2 || first.length > 12 || rows.some(row => row.length !== first.length)) return false;
  for (const [i, row] of rows.entries()) {
    const step = i && rows[i - 1]![0]!.baseline - row[0]!.baseline;
    if (i && (step < .8 * first[0]!.em || step > 2.5 * first[0]!.em)) return false;
    if (row.some((cell, j) => j && cell.bbox[0] - row[j - 1]!.bbox[2] < cell.em)) return false;
  }
  return first.every((cell, j) => {
    const edges = rows.map(row => row[j]!.bbox);
    return [0, 1, 2].some(index => {
      const anchors = edges.map(b => index === 1 ? (b[0] + b[2]) / 2 : b[index]!);
      return Math.max(...anchors) - Math.min(...anchors) < .5 * cell.em;
    });
  });
}

// Require a whole rectangular run. Preserve a printed ditto mark and
// empty-looking punctuation; a nearby row does not supply a missing value.
function alignedRuns(runs: FigureRun[]) {
  const rows = rowsOf(runs, .12);
  for (let i = 0; i < rows.length;) {
    let j = i + 1;
    while (j < rows.length && rows[j]!.length === rows[i]!.length &&
      rows[j - 1]![0]!.baseline - rows[j]![0]!.baseline <= 2.5 * rows[i]![0]!.em) j++;
    const block = rows.slice(i, j);
    if (aligned(block) && block.every(row => row.some(r => /\d/u.test(r.text)))) return block;
    i = j;
  }
}

function labelGap(a: FigureRun, b: FigureRun): Gap {
  const gap = b.bbox[0] - a.bbox[2], em = Math.max(a.em, b.em);
  if (gap > 4 * em) return 'column';
  if (gap >= -.1 * em && gap < .24 * em && (/^[-–—’']/u.test(b.text) || /[-–—]$/u.test(a.text))) return 'join';
  if (/^[+=<>]$/u.test(a.text) || /^[+=<>]$/u.test(b.text)) return 'space';
  return 'separate';
}

function inventory(runs: FigureRun[], width: number, height: number) {
  if (runs.length < 6 || runs.filter(r => r.text.length <= (runs.length >= 10 ? 3 : 7)).length < .78 * runs.length
    || runs.some(r => r.text.length > 12 || /[=+°]/u.test(r.text))) return;
  const sorted = [...runs].sort(byX);
  const cuts: { start: number; gap: number }[] = [];
  let end = sorted[0]!.bbox[2];
  for (const [i, r] of sorted.entries()) {
    const gap = (r.bbox[0] - end) / r.em;
    if (gap > 3.25) cuts.push({ start: i, gap });
    end = Math.max(end, r.bbox[2]);
  }
  const starts = [0, ...cuts.sort((a, b) => b.gap - a.gap).slice(0, 2).map(item => item.start).sort((a, b) => a - b)];
  for (let i = starts.length - 1; i > 0; i--) {
    const a = starts[i - 1]!, b = starts[i]!, c = starts[i + 1] ?? runs.length;
    if (b - a < 2 && c - b < 2) starts.splice(i, 1);
  }
  const result = starts.map((start, i) => {
    const group = sorted.slice(start, starts[i + 1]).sort((a, b) => b.baseline - a.baseline || byX(a, b));
    // Only collapse identical simple labels. Preserve scripts, color and
    // weight changes as separate occurrences.
    const byText = new Map<string, FigureRun[]>();
    for (const run of group) {
      const simple = /^[\p{L}’'●■]+$/u.test(run.text) && run.glyphs.every(g =>
        g.horizontalBaseline === run.baseline && g.fontSize === run.em && !g.underDot);
      const key = simple ? JSON.stringify([run.text, run.glyphs.map(g => [g.fontName, g.redText, g.fontWeight])])
        : String(byText.size);
      const same = byText.get(key) ?? [];
      same.push(run);
      byText.set(key, same);
    }
    const y = (Math.min(...group.map(r => r.bbox[1])) + Math.max(...group.map(r => r.bbox[3]))) / (2 * height);
    const vertical = y < 1 / 3 ? 'top' : y > 2 / 3 ? 'bottom' : '';
    const horizontal = starts.length === 1 ? '' : i === 0 ? 'left' : i === starts.length - 1 ? 'right' : '';
    const place = [vertical, horizontal].filter(Boolean).join(' ') || 'center';
    return shapeRow('inventory', [...byText.values()], 'separate', 'repeat', { place: place as LabelPlace });
  });
  if (result.every(r => r.text.length <= width)) return result;
}

function diagramLabels(runs: FigureRun[], width: number, height: number) {
  const summary = inventory(runs, width, height);
  if (summary) return summary;
  const output: PositionedRow[] = [];
  const byBand = rowsOf(runs, .74);
  for (const band of byBand) {
    const line: FigureRun[] = [];
    const gaps: Gap[] = [];
    const flush = () => {
      if (line.length) output.push(shapeRow(output.length ? 'row' : 'labels', [line], 'space', 'space', { gaps: [...gaps] }));
      line.length = gaps.length = 0;
    };
    let count = output.length ? 2 : 17;
    for (const run of band) {
      if (count + run.text.length + 3 > width && line.length) { flush(); count = 2; }
      if (line.length) gaps.push(labelGap(line.at(-1)!, run));
      count += run.text.length + 3;
      line.push(run);
    }
    flush();
  }
  return output;
}

function nearby(box: PdfiumBox, regions: readonly PdfiumBox[], pad: number) {
  return regions.some(r => box[0] < r[2] + pad && box[2] > r[0] - pad && box[1] < r[3] + pad && box[3] > r[1] - pad);
}

function ordinary(item: PositionedUnit): Part {
  return item.split ? [shapeRow('fragment', [item.runs!], 'space')] : item.line;
}

function packBand(band: PositionedUnit[], regions: readonly PdfiumBox[], width: number, height: number): Part[] {
  const runs = band.flatMap(item => item.runs!);
  if (runs.length >= 6) {
    const grid = alignedRuns(runs);
    if (grid) {
      const members = new Set(grid.flat());
      const selected = band.filter(item => item.runs!.some(run => members.has(run)));
      const first = band.indexOf(selected[0]!);
      if (selected.every(item => item.runs!.every(r => members.has(r))) && band.indexOf(selected.at(-1)!) === first + selected.length - 1) {
        const rows = grid.map((row, i) => shapeRow(i ? 'row' : 'aligned', row.map(cell => [cell]), 'column'));
        if (rows.every(row => row.text.length <= width)) return [
          ...packBand(band.slice(0, first), regions, width, height), rows, ...packBand(band.slice(first + selected.length), regions, width, height),
        ];
      }
    }
    if (runs.filter(run => nearby(run.bbox, regions, run.em * 2)).length >= 3) {
      const rows = diagramLabels(runs, width, height);
      if (rows.length < band.length) return [rows];
    }
  }
  if (band.some(item => item.split)) {
    const across = [...band].sort((a, b) => a.box[0] - b.box[0]);
    const groups: PositionedUnit[][] = [];
    let right = -Infinity;
    for (const unit of across) {
      if (unit.box[0] - right > 4 * unit.runs![0]!.em) groups.push([]);
      groups.at(-1)!.push(unit);
      right = Math.max(right, unit.box[2]);
    }
    return groups.flatMap(group => group.sort((a, b) => a.box[1] - b.box[1]).map(ordinary));
  }
  return band.map(ordinary);
}

export function labelBands(input: PositionedUnit[], regions: readonly PdfiumBox[], width: number, height: number) {
  const sorted = [...input].sort((a, b) => a.box[1] - b.box[1] || a.box[0] - b.box[0]);
  const output: Part[] = [];
  let band: PositionedUnit[] = [], notes: PositionedUnit[] = [], bottom = -Infinity;
  const flush = () => {
    const packed = packBand(band, regions, width, height);
    if (notes.length && !packed.some(item => Array.isArray(item))) {
      output.push(...[...band, ...notes].sort((a, b) => a.box[1] - b.box[1]).map(ordinary));
    } else {
      // Keep notes next to the illustration, before a following data grid.
      const grid = packed.findIndex(item => Array.isArray(item) && item[0]?.layout?.kind === 'aligned');
      if (grid >= 0 && notes.length) {
        const rows = packed[grid] as PositionedRow[];
        const top = rows[0]!.bbox[1];
        const before = notes.filter(n => n.box[3] <= top);
        packed.splice(grid, 0, ...before.map(ordinary));
        notes = notes.filter(n => n.box[3] > top);
      }
      output.push(...packed, ...notes.map(ordinary));
    }
    band = [];
    notes = [];
    bottom = -Infinity;
  };
  const bound = Math.max(...sorted.map(s => s.box[2])) - Math.min(...sorted.map(s => s.box[0]));
  const compact = (item: PositionedUnit) => item.runs?.length && item.runs.reduce((n, run) => n + run.text.length, 0) <= 22
    && !item.runs.some(r => r.text.length > 16 || /^[■●]\s|^[\p{Ll}]{6,}[.!?]$/u.test(r.text));
  const held = new Set<PositionedUnit>();
  for (const [index, item] of sorted.entries()) {
    if (held.has(item)) continue;
    if (!compact(item)) {
      // A separate note alongside a picture can cross many rows of short
      // labels. Keep the lines of that note together beside the same band.
      const ink = item.box, em = ink[3] - ink[1];
      const note = [item];
      // Independently drawn labels beside a multi-line note need not
      // interrupt consecutive lines sharing the note's own text column.
      if (em > 0 && ink[2] - ink[0] < .53 * bound) {
        let last = ink;
        for (const next of sorted.slice(index + 1, index + 17)) {
          const b = next.box;
          if (b[1] - last[3] > em) break;
          if (b[2] <= ink[0] || b[0] >= ink[2]) continue;
          if (compact(next) || held.has(next) || b[1] < last[3] - .12 * em
            || Math.abs(b[0] - ink[0]) > em || Math.abs(b[2] - ink[2]) > 2 * em) break;
          held.add(next);
          note.push(next);
          last = b;
        }
      }
      if (em > 0 && ink[2] - ink[0] < .53 * bound && band.length >= 3 && ink[1] <= bottom + 2 * em
        && sorted.some(other => compact(other) && other.box[1] < ink[3] && other.box[3] > ink[1]
          && (other.box[0] > ink[2] || other.box[2] < ink[0]) && nearby(other.box, regions, em))) {
        notes.push(...note);
        continue;
      }
      flush();
      output.push(...note.map(ordinary));
      continue;
    }
    if (item.box[1] - bottom > item.runs![0]!.em * 3) flush();
    band.push(item);
    bottom = Math.max(bottom, item.box[3]);
  }
  flush();
  return output;
}
