import { child, children, get, A, P } from './pptx-xml.js';
import type { PptxBox, PptxShapeNode, PptxText } from './pptx-types.js';

export interface PositionedReading {
  node?: PptxShapeNode;
  binaryBox?: PptxBox;
  text?: PptxText;
  paragraphs?: PptxText[];
  formula?: PptxText;
}

function box(item: PositionedReading) {
  return item.binaryBox ?? (item.node?.gridTrusted ? item.node.box : undefined);
}

function contains(target: PositionedReading, inner: PptxBox): boolean {
  const outer = box(target)!;
  // Text anchors cover the paragraph rather than the exact font descender.
  // A binary formula can extend just below it while sharing the same line.
  const descent = target.binaryBox ? Math.max(0, inner[3] - inner[1]) / (target.paragraphs ? 4 : 12) : 0;
  return outer[0] <= inner[0] && outer[1] <= inner[1] && outer[2] >= inner[2] && outer[3] + descent >= inner[3];
}

function literalGaps(shape: PptxShapeNode, reading: PptxText): RegExpMatchArray[] {
  const body = child(shape.element, P, 'txBody');
  const [paragraph, extra] = children(body, A, 'p');
  const [run, other] = children(paragraph, A, 'r');
  const bodyProperties = child(body, A, 'bodyPr');
  if (!paragraph || !run || other || extra || get(bodyProperties, 'wrap') !== 'none'
      || get(bodyProperties, 'vert') && get(bodyProperties, 'vert') !== 'horz'
      || paragraph.children.some(node => !['pPr', 'r', 'endParaRPr'].includes(node.local))
      || child(run, A, 't')?.text !== reading.text) return [];
  return Array.from(reading.text.matchAll(/(?<=\S) {4,}(?=\S)/gu));
}

const height = (b: PptxBox) => b[3] - b[1];
const centerY = (item: PositionedReading) => (box(item)![1] + box(item)![3]) / 2;

function matchRows<T extends PositionedReading>(target: T, overlays: T[]) {
  const group = target.paragraphs;
  if (group && overlays.length < 2) return;
  const paragraphs = group ?? [target.text!];
  if (group && (group.length > 1024 || group.reduce((size, row) => size + row.text.length, 0) > 65536)) return;
  const compact = !group && target.binaryBox
    && overlays.every(item => height(target.binaryBox!) <= height(box(item)!) * 2.5);
  const rows = paragraphs.map(prose => ({
    prose, gaps: target.binaryBox
      ? Array.from(prose.text.matchAll(compact ? /(?<=\S) {2,}(?=\S)/gu : /(?<=\S) {3,}(?=\S)/gu))
      : literalGaps(target.node!, prose),
  })).filter(row => row.gaps.length);
  if (!rows.length && target.binaryBox) return [];
  const gapCount = rows.reduce((count, row) => count + row.gaps.length, 0);
  if (gapCount !== overlays.length) {
    // Short runs can be ordinary interword spacing. Only separate the two
    // widths if every retained gap is at least twice as wide as the others.
    if (!group || gapCount < overlays.length) return;
    const widths = rows.flatMap(row => row.gaps.map(gap => gap[0].length)).sort((a, b) => b - a);
    const narrowest = widths[overlays.length - 1]!;
    if (narrowest < 2 * widths[overlays.length]!) return;
    for (const row of rows) row.gaps = row.gaps.filter(gap => gap[0].length >= narrowest);
  }

  // Verify the entire assignment before projecting any row. Each paragraph
  // must correspond to one distinct band of non-overlapping formula boxes.
  const ordered = overlays.sort((a, b) => centerY(a) - centerY(b));
  const matched = [];
  let cursor = 0, floor = -Infinity;
  for (const { prose, gaps } of rows) {
    if (!gaps.length) continue;
    if (!prose.sourceObject) return;
    const entries = ordered.slice(cursor, cursor + gaps.length);
    cursor += entries.length;
    if (target.binaryBox) {
      const top = Math.max(...entries.map(entry => box(entry)![1]));
      const bottom = Math.min(...entries.map(entry => box(entry)![3]));
      const shortest = Math.min(...entries.map(entry => height(box(entry)!)));
      if (bottom - top < shortest / 2 || entries.some(entry => box(entry)![1] + height(box(entry)!) / 8 < floor)) return;
      floor = Math.max(...entries.map(entry => box(entry)![3] - height(box(entry)!) / 8));
    }
    entries.sort((a, b) => box(a)![0] - box(b)![0]);
    if (entries.some((entry, i) => i > 0 && box(entry)![0] < box(entries[i - 1]!)![2])) return;
    matched.push({ prose, gaps, entries });
  }
  return matched;
}

export function positionMath<T extends PositionedReading>(blocks: readonly T[]): T[] {
  const formulas = blocks.filter(block => block.formula && box(block));
  if (!formulas.length || blocks.length > 1024) return [...blocks];
  const targets = blocks.filter(block => (block.text || block.paragraphs) && box(block));
  const byTarget = new Map<T, T[]>();
  for (const formula of formulas) {
    const bounds = box(formula)!;
    const matches = targets.filter(block => block !== formula && contains(block, bounds));
    if (matches.length !== 1) continue;
    const target = matches[0]!;
    const overlays = byTarget.get(target) ?? [];
    overlays.push(formula);
    byTarget.set(target, overlays);
  }
  const consumed = new Set<T>();
  for (const [target, overlays] of byTarget) {
    const matches = matchRows(target, overlays);
    if (!matches) {
      const source = target.text?.sourceObject;
      if (source) for (const entry of overlays) entry.formula!.positionedOverText = source.replace(/\/paragraph-\d+$/u, '');
      continue;
    }
    for (const { prose, gaps, entries } of matches) {
      let end = 0, projected = '';
      for (const [index, gap] of gaps.entries()) {
        const entry = entries[index]!;
        projected += prose.text.slice(end, gap.index!) + ' ' + entry.formula!.text + ' ';
        end = gap.index! + gap[0].length;
        if (entry.formula!.previewText) prose.previewText = true;
        consumed.add(entry);
      }
      prose.readingText = projected + prose.text.slice(end);
      prose.prov[0]!.readingPosition = {
        method: 'positioned-formulas-in-literal-gaps',
        formulas: entries.map(({ formula }, index) => ({
          sourceObject: formula!.sourceObject, bbox: formula!.prov[0]?.bbox,
          start: gaps[index]!.index, end: gaps[index]!.index! + gaps[index]![0].length,
        })),
      };
    }
  }
  return blocks.filter(block => !consumed.has(block));
}
