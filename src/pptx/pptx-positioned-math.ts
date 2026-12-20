import { placedDisplays } from './pptx-formula-layout.js';
import { readingOrder } from '../office/office-reading-order.js';
import { union } from './pptx-geometry.js';
import { child, children, get, A, P } from './pptx-xml.js';
import type { PptxBox, PptxItem, PptxShapeNode, PptxText } from './pptx-types.js';

export interface PositionedReading {
  node?: PptxShapeNode;
  binaryBox?: PptxBox;
  text?: PptxText;
  paragraphs?: PptxText[];
  formula?: PptxText;
  identifier?: PptxText;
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

export function literalParagraph(shape: PptxShapeNode, reading: PptxText) {
  const body = child(shape.element, P, 'txBody');
  const paragraphs = children(body, A, 'p'), at = reading.prose?.paragraph ?? 1;
  const paragraph = paragraphs[at - 1];
  const bodyProperties = child(body, A, 'bodyPr');
  if (!paragraph || reading.readingText || reading.alignedColumns || reading.partlyOccluded
      || get(bodyProperties, 'vert') && get(bodyProperties, 'vert') !== 'horz'
      || paragraph.children.some(node => !['pPr', 'r', 'endParaRPr'].includes(node.local))) return;
  const runs = children(paragraph, A, 'r');
  if (!runs.length || runs.map(run => child(run, A, 't')?.text ?? '').join('') !== reading.text) return;
  return { count: paragraphs.length, wrap: get(bodyProperties, 'wrap') };
}

function literalGaps(shape: PptxShapeNode, reading: PptxText) {
  const frame = literalParagraph(shape, reading);
  if (!frame) return [];
  if (frame.count > 1) {
    if (!reading.prose) return [];
    const gaps = Array.from(reading.text.matchAll(/ {4,}(?=\S)/gu));
    return gaps.length > 1 ? gaps : [];
  }
  const em = reading.prose?.emuPerEm;
  const single = em && shape.box && height(shape.box) <= 1.8 * em;
  const gaps = Array.from(reading.text.matchAll(single ? /(?<=\S) {3,}(?=\S)/gu : /(?<=\S) {4,}(?=\S)/gu));
  if (frame.wrap !== 'none' && !single && (!em || gaps.length < 2)) return [];
  return gaps;
}

const height = (b: PptxBox) => b[3] - b[1];
const centerY = (item: PositionedReading) => (box(item)![1] + box(item)![3]) / 2;

const slot = /[(（,，]\t* {4,}(?=[,，])/u;

function itemOf(item: PositionedReading) { return item.formula ?? item.identifier!; }

// Some binary lists place an independent field name over a literal
// empty argument. Require corroboration in the same shape and a distinct
// band for every formula and identifier before joining any of the slots.
function fieldCandidate(target: PositionedReading, candidate: PositionedReading) {
  const b = candidate.binaryBox, word = candidate.identifier?.text;
  if (!target.binaryBox || !b || !word || !target.paragraphs || target.paragraphs.length > 128
    || b[2] - b[0] <= 0 || b[2] - b[0] > 6 * height(b) || !contains(target, b)) return false;
  let found = false, hole = false;
  for (const row of target.paragraphs) {
    if (row.text.length > 1024) return false;
    if (slot.test(row.text)) hole = true;
    if (!found && row.text.split(/[^\p{L}\p{N}_]+/u).includes(word)) found = true;
  }
  return found && hole;
}

function matchRows<T extends PositionedReading>(target: T, overlays: T[]) {
  const group = target.paragraphs;
  if (group && overlays.length < 2 && !target.binaryBox) return;
  const paragraphs = group ?? [target.text!];
  const fields = overlays.some(item => item.identifier);
  const verifyBands = target.binaryBox && group && (fields || overlays.length === 1 || group.some(row => row.label === 'list_item'));
  if (group && (group.length > 1024 || group.reduce((size, row) => size + row.text.length, 0) > 65536)) return;
  const compact = !group && target.binaryBox
    && overlays.every(item => height(target.binaryBox!) <= height(box(item)!) * 2.5);
  const rows = paragraphs.map(prose => ({
    prose, gaps: target.binaryBox
      ? Array.from(prose.text.matchAll(compact ? /(?<=\S) {2,}(?=\S)/gu : /(?<=\S)\t* {3,}(?=\S)/gu))
      : literalGaps(target.node!, prose),
  })).filter(row => row.gaps.length);
  if (!rows.length && target.binaryBox) return [];
  const gapCount = rows.reduce((count, row) => count + row.gaps.length, 0);
  const operators = !!(target.binaryBox && group && !fields && gapCount === overlays.length
    && overlays.every(entry => /^\$(?:\\overset\{[A-Za-z]\}\{)?\\(?:left|right|leftright)arrow\}?\$$/u.test(entry.formula!.text))
    && rows.every(({ prose, gaps }) => gaps.every(gap => {
      const start = gap.index!, end = start + gap[0].length;
      return gap[0].length >= 5 && /[\p{L}\p{N})）\]]/u.test(prose.text[start - 1]!)
        && /[\p{L}\p{N}(（\[]/u.test(prose.text[end]!);
    })));
  if (group && overlays.length < 2 && !operators) return;
  const enclosed = !!(group && verifyBands && !fields && gapCount === overlays.length && rows.every(({ prose, gaps }) =>
    gaps.length === 1 && /[(（]/u.test(prose.text[gaps[0]!.index! - 1]!)
      && /[)）]/u.test(prose.text[gaps[0]!.index! + gaps[0]![0].length]!)));
  if (gapCount !== overlays.length) {
    // Short runs can be ordinary interword spacing. Only separate the two
    // widths if every retained gap is at least twice as wide as the others.
    if (verifyBands || !group || !target.binaryBox || gapCount < overlays.length) return;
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
    if (!target.binaryBox && target.node && prose.prose) {
      const count = children(child(target.node.element, P, 'txBody'), A, 'p').length;
      if (!count) return;
      const step = height(box(target)!) / count;
      const y = box(target)![1] + (prose.prose.paragraph - 0.5) * step;
      if (entries.some(item => Math.abs(centerY(item) - y) > step / 2)) return;
    }
    if (target.binaryBox || entries.length > 1) {
      const top = Math.max(...entries.map(entry => box(entry)![1]));
      const bottom = Math.min(...entries.map(entry => box(entry)![3]));
      const shortest = Math.min(...entries.map(entry => height(box(entry)!)));
      if (shortest <= 0 || entries.some(entry => box(entry)![1] + height(box(entry)!) / 8 < floor)) return;
      // A wrapped sentence may use one separate arrow per physical
      // line. Only a fully ordered series may cross paragraph bands.
      if (bottom - top < shortest / 2) {
        if (!operators || entries.some((entry, i) => i > 0 && centerY(entry) - centerY(entries[i - 1]!) <
          .75 * Math.max(height(box(entry)!), height(box(entries[i - 1]!)!)))) return;
      } else entries.sort((a, b) => box(a)![0] - box(b)![0]);
      floor = Math.max(...entries.map(entry => box(entry)![3] - height(box(entry)!) / 8));
    }
    if (entries.some((entry, i) => i > 0 && box(entry)![0] < box(entries[i - 1]!)![2]
      && (!operators || centerY(entry) - centerY(entries[i - 1]!) < height(box(entry)!) * .75))) return;
    if (verifyBands) {
      // The shape is the only saved vertical extent. List line spacing
      // can leave bottom padding, so allow a shorter common pitch.
      const base = target.binaryBox!, index = paragraphs.indexOf(prose), pitch = height(base) / paragraphs.length;
      if (!pitch || prose.readingText || prose.highlights?.length) return;
      for (const [i, entry] of entries.entries()) {
        const y = centerY(entry) - base[1], center = (index + .5) * pitch;
        const tolerance = operators ? .95 : enclosed ? 1.35 : .55;
        if (y < center * .78 - (operators ? .5 : .35) * pitch || y > center + tolerance * pitch || y < center - 1.05 * pitch) return;
        if (fields) {
          const gap = gaps[i]!, start = gap.index!, end = start + gap[0].length;
          const isField = slot.test(prose.text.slice(start - 1, end + 1));
          if (isField !== !!entry.identifier) return;
          if (entry.identifier) {
            const [l, , r] = box(entry)!;
            const at = ((l + r) / 2 - base[0]) / (base[2] - base[0]);
            if (gap[0].length < entry.identifier.text.length || !(at > 0 && at <= end / prose.text.length + .15)) return;
          }
        }
      }
    }
    matched.push({ prose, gaps, entries });
  }
  return matched;
}

export function positionMath<T extends PositionedReading>(blocks: readonly T[]): T[] {
  const visible = (item: PptxText) => item.content_layer === 'body' && !item.partlyOccluded;
  const formulas = blocks.filter(block => block.formula && visible(block.formula) && box(block));
  if (!formulas.length || blocks.length > 1024) return [...blocks];
  const targets = blocks.filter(block => (block.text && visible(block.text) || block.paragraphs?.every(visible)) && box(block));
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
  if (byTarget.size && blocks.length <= 256) for (const field of blocks) {
    if (!field.identifier || !field.binaryBox || !visible(field.identifier)) continue;
    const targets = [...byTarget.keys()].filter(t => fieldCandidate(t, field));
    if (targets.length === 1) byTarget.get(targets[0]!)!.push(field);
  }
  const consumed = new Set<T>();
  for (const [target, overlays] of byTarget) {
    const matches = matchRows(target, overlays);
    if (!matches) {
      if (target.node && target.text && placedDisplays(target.node, target.text,
        overlays.map(placed => ({ item: placed.formula!, box: box(placed)! })))) {
        for (const entry of overlays) consumed.add(entry);
        continue;
      }
      const source = target.text?.sourceObject ?? target.paragraphs?.[0]?.sourceObject;
      if (source) for (const entry of overlays) if (entry.formula) entry.formula.positionedOverText = source.replace(/\/paragraph-\d+$/u, '');
      continue;
    }
    for (const { prose, gaps, entries } of matches) {
      const mixed = entries.some(item => item.identifier);
      let end = 0, projected = '';
      for (const [index, gap] of gaps.entries()) {
        const entry = entries[index]!;
        const before = prose.text.slice(end, gap.index!);
        if (/^[.。！？，；、,:;!?]/u.test(before)) projected = projected.trimEnd();
        const placed = itemOf(entry);
        projected += entry.identifier ? before + placed.text
          : before + (gap.index && !/[。！？，；、]$/u.test(before) ? ' ' : '') + (placed.readingText ?? placed.text) + ' ';
        end = gap.index! + gap[0].length;
        if (placed.previewText) prose.previewText = true;
        consumed.add(entry);
      }
      const tail = prose.text.slice(end);
      prose.readingText = (/^[.。！？，；、,:;!?]/u.test(tail) ? projected.trimEnd() : projected) + tail;
      prose.prov[0]!.readingPosition = {
        method: mixed ? 'positioned-fields-in-literal-gaps' : 'positioned-formulas-in-literal-gaps',
        [mixed ? 'fields' : 'formulas']: entries.map((entry, index) => ({
          ...(mixed && { kind: entry.identifier ? 'identifier' : 'formula' }),
          sourceObject: itemOf(entry).sourceObject, bbox: itemOf(entry).prov[0]?.bbox,
          start: gaps[index]!.index, end: gaps[index]!.index! + gaps[index]![0].length,
        })),
      };
    }
  }
  return blocks.filter(block => !consumed.has(block));
}

interface SlideBlock extends PositionedReading { box: PptxBox | null; items?: PptxItem[] }

function inline(block: SlideBlock) {
  const item = block.items?.length === 1 && block.items[0];
  return item && item.label === 'paragraph' && item.content_layer === 'body' && !item.generated
    && !item.partlyOccluded && !item.positionedOverText && !item.text.includes('\n')
    && (block.formula || block.text || block.binaryBox) && box(block);
}

// Neighboring pieces of one line can look like separate columns to XY-cut.
// Keep close, baseline-aligned formula fragments together during ordering,
// then return the original blocks with their independent provenance.
export function orderSlideBlocks<T extends SlideBlock>(blocks: T[]): T[] {
  const groups = new Map<T, T[]>(), absorbed = new Set<T>();
  if (blocks.some(item => item.formula)) {
    const candidates = blocks.filter(inline).sort((a, b) => centerY(a) - centerY(b));
    for (let at = 0; at < candidates.length;) {
      const first = candidates[at++]!, y = centerY(first);
      const line = [first];
      let h = height(box(first)!);
      while (at < candidates.length) {
        const next = candidates[at]!;
        h = Math.min(h, height(box(next)!));
        if (centerY(next) - y > h / 3) break;
        line.push(next);
        at++;
      }
      line.sort((a, b) => box(a)![0] - box(b)![0]);
      for (let start = 0; start < line.length;) {
        let end = start + 1;
        while (end < line.length) {
          const a = box(line[end - 1]!)!, b = box(line[end]!)!;
          const gap = b[0] - a[2];
          const scale = Math.min(height(a), height(b));
          // A short left label and a centered display equation can have
          // a wider gutter than two inline fragments.
          const label = !line[end - 1]!.formula && line[end]!.formula && a[2] - a[0] <= 2.5 * height(a)
            && b[2] - b[0] >= 2.5 * scale && Math.abs(centerY(line[end - 1]!) - centerY(line[end]!)) <= scale / 6;
          if (gap > scale * (label ? 2.5 : 0.5) || -gap * 2 >= Math.min(a[2] - a[0], b[2] - b[0])) break;
          end++;
        }
        if (end - start > 1) {
          const row = line.slice(start, end);
          if (row.some(item => item.formula) && row.some(item => !item.formula)) {
            groups.set(row[0]!, row);
            for (const item of row.slice(1)) absorbed.add(item);
            // Keep all shape identities. The view joins only the same
            // consecutive, fully visible row after suppression and ordering.
            const members = row.map(item => item.items![0]! as PptxText);
            if (members.length <= 6 && members.every(item => !item.visualDetail && !item.previewText)
              && members.reduce((size, item) => size + item.text.length, 0) <= 600) {
              const source = members[0]!.prov?.[0];
              if (source) source.formulaLine = members.map(item => item.self_ref);
            }
          }
        }
        start = end;
      }
    }
  }
  if (!groups.size) return readingOrder(blocks.map(block => block.box)).map(i => blocks[i]!);
  const units = blocks.filter(block => !absorbed.has(block));
  const boxes = units.map(block => groups.has(block) ? union(groups.get(block)!.map(item => item.box)) : block.box);
  return readingOrder(boxes).flatMap(index => groups.get(units[index]!) ?? units[index]!);
}
