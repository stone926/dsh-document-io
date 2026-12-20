import { operatorGroups } from './pptx-operator-groups.js';
import { outlineEntries } from './pptx-outline-reading.js';
import { lineLayouts } from './pptx-line-layout.js';
import { braceGroups, pictureGroups, type SpatialCell } from './pptx-spatial-groups.js';
import type { PptxItem, PptxPage, PptxText } from './pptx-types.js';

export interface SpatialEntry { literal?: string; item: PptxItem; layoutText?: string; prefix?: string; joined?: PptxItem[]; separator?: string }

function isLabel(item: PptxItem): item is PptxText {
  return item.label === 'paragraph' && !item.marker && !item.generated && !item.readingText
    && !item.positionedOverText && !item.partlyOccluded && !item.visualDetail && !item.previewText
    && !item.formulaColumnRows && !item.prov[0]?.readingPosition
    && item.text.length <= 140 && Boolean(item.text.trim()) && !/[$\r\n]/u.test(item.text);
}

function cellsOf(items: readonly PptxItem[]) {
  const cells: SpatialCell[] = [];
  const byShape = new Map<string, SpatialCell>();
  const ambiguous = new Set<SpatialCell>();
  for (const item of items) {
    const box = item.prov[0]?.bbox;
    if (item.content_layer !== 'body' || !box || box.l >= box.r || box.t >= box.b) continue;
    const picture = item.label === 'picture' && !item.equationPreview && !item.modelPreview && !item.ink;
    if (!picture && item.label !== 'paragraph') continue;
    const source = !picture && item.sourceObject?.replace(/\/paragraph-\d+$/u, '');
    const sibling = source && byShape.get(source);
    if (sibling) {
      if (sibling.box[0] !== box.l || sibling.box[1] !== box.t || sibling.box[2] !== box.r || sibling.box[3] !== box.b
        || item.sourceObject?.includes('/paragraph-') && sibling.items.some(p => p.sourceObject === item.sourceObject)) ambiguous.add(sibling);
      sibling.items.push(item);
      continue;
    }
    const cell = { items: [item], box: [box.l, box.t, box.r, box.b], picture, children: [] } satisfies SpatialCell;
    if (source) byShape.set(source, cell);
    cells.push(cell);
  }
  return cells.filter(cell => cell.picture || !ambiguous.has(cell) && cell.items.length <= 4 && cell.items.every(isLabel));
}

function labelEntries(cell: SpatialCell, depth: number): SpatialEntry[] {
  const text = cell.items.map(item => 'text' in item ? item.text.trim() : '');
  const join = text.length > 1 && text.join('').length <= 38 && (
    text.every(part => /^\p{Script=Han}+$/u.test(part)) && text.every(part => part.length <= 5)
    || text.slice(1).every(part => /^[（(].+[）)]$/u.test(part)));
  const indent = '  '.repeat(depth);
  const prefix = depth ? indent + (cell.prefix === '[right] ' ? cell.prefix : '- ') : cell.prefix;
  if (join) return [{ item: cell.items[0]!, prefix, joined: cell.items }];
  return cell.items.map((item, i) => ({ item, prefix: i ? indent + '  ' : prefix }));
}

// Work on the reading projection only. The original shape text, paragraphs,
// ordinals and bounds remain available to timing, search and exports.
export function* spatialReading(page: PptxPage, items: readonly PptxItem[], width: number): Generator<SpatialEntry> {
  const entries = outlineEntries(page, operatorGroups(page, layout(page, items)));
  const placed = page.shapeGraph?.unresolved?.length && items.length <= 512
    ? lineLayouts(page.shapeGraph, items, width, isLabel) : undefined;
  const emitted = new Set<string>();
  for (let i = 0; i < entries.length; i++) {
    const current = entries[i]!;
    const group = placed?.get(current.item);
    if (group) {
      const key = group.items[0]!.self_ref;
      if (!emitted.has(key)) {
        emitted.add(key);
        yield { item: current.item, layoutText: group.text, joined: [current.item, ...group.items.filter(n => n !== current.item)] };
      }
      continue;
    }
    const ids = current.item.prov[0]?.formulaLine;
    if (ids && ids.length > 1 && ids.every((id, j) => {
      const member = entries[i + j];
      return member && !member.joined && !member.prefix && member.item.self_ref === id;
    })) {
      yield { item: current.item, joined: entries.slice(i, i + ids.length).map(row => row.item), separator: ' ' };
      i += ids.length - 1;
    } else yield current;
  }
}

function layout(page: PptxPage, items: readonly PptxItem[]): SpatialEntry[] {
  const original = () => items.map(item => ({ item }));
  if (page.shapeGraph || items.length > 512
      || !page.layoutBraces?.length && items.filter(item => item.label === 'picture').length < 4) return original();
  const cells = cellsOf(items);
  const labels = cells.filter(c => !c.picture), pictures = cells.filter(c => c.picture);
  if (page.layoutBraces?.length && page.layoutBraces.length <= 48) braceGroups(page.layoutBraces, labels, pictures);
  if (pictures.length >= 4) pictureGroups(pictures, labels);
  const root = new Map<PptxItem, SpatialCell>();
  for (const cell of cells) {
    if (!cell.parent && !cell.children.length) continue;
    let parent = cell, depth = 0;
    while (parent.parent) {
      if (++depth > 8) return original();
      parent = parent.parent;
    }
    for (const item of cell.items) root.set(item, parent);
  }
  if (!root.size) return original();
  const result: SpatialEntry[] = [], seen = new Set<SpatialCell>();
  const visit = (cell: SpatialCell, depth: number) => {
    result.push(...labelEntries(cell, depth));
    for (const child of cell.children) visit(child, depth + 1);
  };
  for (const item of items) {
    const group = root.get(item);
    if (!group) result.push({ item });
    else if (!seen.has(group)) {
      seen.add(group);
      visit(group, 0);
    }
  }
  return result;
}
