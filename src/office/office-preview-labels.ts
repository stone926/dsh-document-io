import { counted } from './shape-labels.js';
import { labelPositions } from './office-emf-label-positions.js';
import { wmfArrowRows } from './office-wmf-arrows.js';
import { wmfLabelPositions } from './office-wmf-label-positions.js';
import type { PreviewName } from './object-caption.js';

export interface PreviewGlyph {
  text: string;
  group: number;
  x: number;
  y: number;
  height: number;
  offset: number;
}

export const labelSource = (name: PreviewName) => name === 'Visio' || name === 'ChemWindow' || name === 'ChemDraw';

interface Label { x: number; y: number; right: number; height: number; text: string }

type Positioned = { x: number; y: number; height: number };
function byRow<T extends Positioned>(items: T[]) {
  const rows: T[][] = [];
  for (const item of items.sort((a, b) => a.y - b.y)) {
    const row = rows.at(-1), first = row?.[0];
    if (!row || !first || Math.abs(item.y - first.y) > Math.max(1, Math.min(item.height, first.height) * .2)) {
      rows.push([item]);
    } else row.push(item);
  }
  return rows.map(row => row.sort((a, b) => a.x - b.x));
}

// Different fonts in the same symbol group can be painted in independent
// batches. Only use a script when its smaller size and displacement agree
// with one baseline. A second possible owner makes the reading ambiguous.
function labelRuns(part: PreviewGlyph[]): Label[] | undefined {
  const largest = Math.max(...part.map(g => g.height));
  const scripted = !!part[0]!.group;
  const main = part.filter(g => !scripted || g.height >= largest * .81);
  const rows = byRow(main);
  for (const g of part) {
    if (!scripted || g.height >= largest * .81) continue;
    const peers = rows.filter(([base]) => base && Math.abs(g.y - base.y) <= base.height * .59);
    if (peers.length !== 1 || g.height < largest * .43) return;
    peers[0]!.push(g);
  }
  const out: Label[] = [];
  for (const row of rows) {
    const baseline = row[0]!.y, size = scripted ? largest : row[0]!.height;
    let label: Label | undefined, last: PreviewGlyph | undefined;
    for (const g of row.sort((a, b) => a.x - b.x)) {
      if (last && g.x - last.x < .07 * size) return;
      if (!last || !label || g.x - last.x > size * 1.32) {
        label = { x: g.x, y: baseline, right: g.x, height: size, text: '' };
        out.push(label);
      }
      if (scripted && g.height < largest * .81) {
        if (!last || last.height < largest * .81 || g.x - last.x > largest
          || !/[\p{L}\p{N})]$/u.test(label.text) || !/^[\p{L}\d*]$/u.test(g.text)
          || Math.abs(g.y - baseline) < .13 * largest) return;
        label.text += (g.y > baseline ? '_{' : '^{') + g.text + '}';
      } else label.text += g.text;
      label.right = g.x;
      last = g;
    }
  }
  return out.filter(cell => cell.text.trim());
}

const clean = (cell: Label) => cell.text.replace(/\s+/gu, ' ').trim();

function aligned(a: Label[], b: Label[]) {
  return a.length === b.length && a.every((cell, index) => {
    const next = b[index]!;
    return Math.abs(cell.x + cell.right - next.x - next.right) <= 1.6 * Math.min(cell.height, next.height);
  });
}

function reading(rows: Label[][]) {
  const first = rows[0]!, second = rows[1];
  if (first.length >= 3 && second && aligned(first, second)) {
    return rows.map(row => row.map(clean).join(' │ '));
  }
  const bottom = rows.at(-1)!, above = rows.at(-2);
  if (above && bottom.length > 1 && aligned(above, bottom)
    && bottom[0]!.y - above[0]!.y < 1.45 * above[0]!.height
    && above.every((cell, i) => /\p{Script=Han}/u.test(cell.text) && /\p{Script=Han}/u.test(bottom[i]!.text))
    && above.some((cell, i) => /[(（][^）)]*$/u.test(cell.text) && /^[^(（]*[）)]/u.test(bottom[i]!.text))) {
    return [...rows.slice(0, -2).map(row => row.map(clean).join(' · ')),
      above.map((cell, i) => clean(cell) + clean(bottom[i]!)).join(' · ')];
  }
  // Isolated ticks and edge weights cannot be assigned to an axis or an
  // endpoint by their text alone. Keep the original diagram for them.
  const names = rows.flatMap(row => row.map(clean)).filter(s => /[\p{L}]/u.test(s));
  if (names.length < 2) return;
  if (names.every(s => /^[a-z]$/iu.test(s)) && names.length === new Set(names).size && names.length === rows.flat().length) {
    return [rows.map(row => row.map(clean).join(' · ')).join(' / ')];
  }
  return [counted(names).join(' · ')];
}

function wmfLabels(bytes: Buffer) {
  const placement = wmfLabelPositions(bytes);
  if (!placement) return;
  const { glyphs, shapes, drawing } = placement;
  const words: string[] = [];
  if (drawing?.length && glyphs.every(g => g.height === glyphs[0]!.height && g.y === glyphs[0]!.y)) {
    const cells = labelRuns(glyphs);
    const lines = cells?.length === 1 && wmfArrowRows(bytes, drawing, cells[0]!);
    if (lines) return { lines, textOffsets: glyphs.map(g => g.offset), strokeOffsets: drawing };
  }
  if (!shapes && byRow(glyphs).length === 1) {
    const cells = labelRuns(glyphs);
    if (!cells || cells.length !== 1 || !/\p{Script=Han}{2}/u.test(cells[0]!.text)
      || /[<>\[\]`$\\]/u.test(cells[0]!.text)) return;
    words.push(clean(cells[0]!));
  } else {
    // Chemical diagrams often store atoms, bond marks, stoichiometry and
    // reaction conditions as independent glyphs. Keep complete words only.
    const baselines = new Map<string, PreviewGlyph[]>();
    for (const g of glyphs) {
      const key = g.height + '/' + g.y;
      const baseline = baselines.get(key) ?? [];
      baseline.push(g);
      baselines.set(key, baseline);
    }
    const cells: Label[] = [], initials: Label[] = [];
    for (const baseline of baselines.values()) {
      for (const cell of labelRuns(baseline) ?? []) {
        const value = clean(cell).replace(/[，、。/]$/u, '');
        const isolated = /^\p{Script=Han}$/u.test(value) && !glyphs.some(g => g.y !== cell.y
          && Math.abs(g.y - cell.y) < .3 * cell.height && Math.abs(g.x - cell.x) < 1.4 * cell.height);
        if (isolated || /^(?:[ivx]+\.\s*)?[a-zA-Z]{0,5}\p{Script=Han}{2,}(?: ?[a-zA-Z])?$/u.test(value)) {
          cells.push({ ...cell, text: value });
        } else if (/^[A-Z]{2,6}$/u.test(value)) initials.push(cell);
      }
    }
    // Keep a separate acronym directly over a centered, short label.
    for (const label of cells) {
      if (!/^\p{Script=Han}{2,4}$/u.test(label.text)) continue;
      const aligned = initials.filter(part => part.height === label.height
        && Math.abs((label.y - part.y) / part.height - 1) < .3
        && Math.abs(label.x + label.right - part.x - part.right) < part.height);
      if (aligned.length === 1) label.text = aligned[0]!.text + ' ' + label.text;
    }
    for (const row of byRow(cells)) for (const cell of row) words.push(cell.text);
  }
  const line = counted(words).join(' · ');
  if (line && line.length <= 180) return { lines: [line], textOffsets: glyphs.map(g => g.offset) };
}

export function drawingLabels(bytes: Buffer) {
  if (bytes.length >= 4 && bytes.readUInt32LE(0) === 0x9ac6cdd7) return wmfLabels(bytes);
  const glyphs = labelPositions(bytes);
  if (!glyphs) return;
  const groups = new Map<number, PreviewGlyph[]>();
  for (const g of glyphs) {
    const part = groups.get(g.group) ?? [];
    part.push(g);
    groups.set(g.group, part);
  }
  const cells: Label[] = [];
  for (const part of groups.values()) {
    const labels = labelRuns(part);
    if (!labels) return;
    cells.push(...labels);
  }
  if (cells.length < 2 || cells.length > 40 || !cells.some(cell => /\p{L}/u.test(cell.text))) return;
  const rows = byRow(cells);
  if (rows.length > 12) return;
  for (const row of rows) {
    if (row.some((label, i) => i && label.x - row[i - 1]!.right < Math.min(label.height, row[i - 1]!.height) * .45)) return;
    if (row.some(cell => !clean(cell) || /[<>\[\]`$\\]/u.test(cell.text))) return;
  }
  const lines = reading(rows);
  if (!lines || lines.join('').length > 320) return;
  return { lines, textOffsets: [...new Set(glyphs.map(g => g.offset))] };
}
