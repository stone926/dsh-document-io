import { child, children, get, A, P } from './pptx-xml.js';
import type { PptxBox, PptxShapeNode, PptxText } from './pptx-types.js';

export interface PositionedReading {
  node?: PptxShapeNode;
  binaryBox?: PptxBox;
  text?: PptxText;
  formula?: PptxText;
}

function box(item: PositionedReading) {
  return item.binaryBox ?? (item.node?.gridTrusted ? item.node.box : undefined);
}

function contains(target: PositionedReading, inner: PptxBox): boolean {
  const outer = box(target)!;
  // Text anchors cover the paragraph rather than the exact font descender.
  // A binary formula can extend just below it while sharing the same line.
  const descent = target.binaryBox ? Math.max(0, inner[3] - inner[1]) / 12 : 0;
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

export function positionMath<T extends PositionedReading>(blocks: readonly T[]): T[] {
  const formulas = blocks.filter(block => block.formula && box(block));
  if (!formulas.length || blocks.length > 1024) return [...blocks];
  const targets = blocks.filter(block => block.text && box(block));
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
    const prose = target.text!, source = prose.sourceObject;
    if (!source) continue;
    const gaps = target.binaryBox ? Array.from(prose.text.matchAll(/(?<=\S) {3,}(?=\S)/gu)) : literalGaps(target.node!, prose);
    overlays.sort((a, b) => box(a)![0] - box(b)![0]);
    if (gaps.length !== overlays.length || overlays.some((entry, index) => index > 0
        && box(entry)![0] < box(overlays[index - 1]!)![2])) {
      const sourceShape = source.replace(/\/paragraph-\d+$/u, '');
      for (const entry of overlays) entry.formula!.positionedOverText = sourceShape;
      continue;
    }
    let end = 0, projected = '';
    for (const [index, gap] of gaps.entries()) {
      const entry = overlays[index]!;
      projected += prose.text.slice(end, gap.index!) + ' ' + entry.formula!.text + ' ';
      end = gap.index! + gap[0].length;
      if (entry.formula!.previewText) prose.previewText = true;
      consumed.add(entry);
    }
    prose.readingText = projected + prose.text.slice(end);
    prose.prov[0]!.readingPosition = {
      method: 'positioned-formulas-in-literal-gaps',
      formulas: overlays.map(({ formula }, index) => ({
        sourceObject: formula!.sourceObject, bbox: formula!.prov[0]?.bbox,
        start: gaps[index]!.index, end: gaps[index]!.index! + gaps[index]![0].length,
      })),
    };
  }
  return blocks.filter(block => !consumed.has(block));
}
