import { pictureCaption } from '../office/object-caption.js';
import type { LineBlock } from '../grid-types.js';
import type { PptxBounds } from './pptx-types.js';
import type { ExtractedStructure, PreparedPicture } from '../resource-types.js';

export const PICTURE_REF = /^#\/pictures\/(\d+)$/;
export const REPEATED_FIGURE_MAPPING = 'repeated-slide-figures';

interface Occurrence { page: number; ordinal: number; picture: number }
interface FigureGroup { first: Occurrence; pages: Set<number>; alt: string; differentAlt: boolean }
interface Candidate { current: Occurrence; group: FigureGroup }
export type FigureViewBlock = LineBlock & { inkSource?: { source: number; folded: boolean }; repeatedFigures?: { pictures: number[]; marker: string; first: number } };

function ordinalList(values: number[]): string {
  const result: string[] = [];
  for (let i = 0; i < values.length;) {
    const start = values[i++]!;
    let end = start;
    while (values[i] === end + 1) end = values[i++]!;
    result.push(start === end ? String(start) : `${start}–${end}`);
  }
  return result.join(',');
}

export function foldRepeatedFigures(entries: LineBlock[], raw: ExtractedStructure, prepared: ReadonlyMap<number, PreparedPicture>,
  slideCount: number, maxLineChars: number): FigureViewBlock[] {
  if (slideCount < 5) return entries;
  const groups = new Map<string, FigureGroup>(), candidates = new Map<LineBlock, Candidate>();
  const inline = new Set<string>();
  for (const entry of entries) {
    const gap = entry.prose?.pictureGap;
    if (gap) inline.add(entry.locations?.[0]?.page + '/' + gap.ordinal);
  }
  for (const entry of entries) {
    const match = !entry.spatialPrefix && entry.label === 'picture' && PICTURE_REF.exec(entry.blockId ?? '');
    if (!match) continue;
    const index = Number(match[1]), item = raw.pictures?.[index], asset = prepared.get(index);
    if (!item?.plainPlacement || item.previewName || item.equationPreview || item.modelPreview || item.ink || !item.sourceOrdinal || asset?.evidenceKind !== 'embedded-asset' || !asset.imageHash) continue;
    const placement = item.prov?.[0], box = placement?.bbox as PptxBounds | undefined;
    if (!box || !placement?.page_no || box.coord_origin !== 'TOPLEFT') continue;
    if (inline.has(placement.page_no + '/' + item.sourceOrdinal)) continue;
    const edges = [box.l, box.t, box.r, box.b];
    if (!edges.every(Number.isFinite) || box.r <= box.l || box.b <= box.t) continue;
    // Preserve the verified asset, crop and source position. Round only sub-EMU transform noise.
    const key = JSON.stringify([asset.imageHash, asset.sourceImage?.sourceSha256, asset.sourceImage?.crop,
      asset.sourceImage?.fillRect, ...edges.map(Math.round)]);
    const current = { page: placement.page_no, ordinal: item.sourceOrdinal, picture: index };
    const alt = JSON.stringify(pictureCaption(item, Infinity) ?? null);
    let group = groups.get(key);
    if (!group) {
      group = { first: current, pages: new Set(), alt, differentAlt: false };
      groups.set(key, group);
    }
    group.pages.add(current.page);
    if (group.alt !== alt) group.differentAlt = true;
    candidates.set(entry, { current, group });
  }

  const minimum = Math.max(4, Math.ceil(slideCount / 2));
  const result: FigureViewBlock[] = [];
  let pending: { entry: LineBlock; candidate: Candidate }[] = [];
  const flush = () => {
    if (!pending.length) return;
    const { entry: firstEntry, candidate: { group } } = pending[0]!;
    const noun = pending.length === 1 ? 'figure' : 'figures';
    const pairs = pending.map(item => item.candidate).sort((a, b) => a.current.ordinal - b.current.ordinal);
    const here = ordinalList(pairs.map(pair => pair.current.ordinal));
    const there = ordinalList(pairs.map(pair => pair.group.first.ordinal));
    const target = 'slides/' + group.first.page + (here !== there ? ' ' + noun + ' ' + there : '');
    const marker = `[repeated ${noun} ${here} · see ${target}]`;
    if (marker.length <= maxLineChars) {
      result.push({ ...firstEntry, endLine: pending.at(-1)!.entry.endLine, generated: true, mapping: REPEATED_FIGURE_MAPPING,
        mergedBlockIds: pending.map(({ entry }) => entry.blockId!), locations: pending.flatMap(({ entry }) => entry.locations ?? []),
        repeatedFigures: { pictures: pending.map(({ candidate }) => candidate.current.picture), marker, first: group.first.page } });
    } else {
      for (const { entry } of pending) result.push(entry);
    }
    pending = [];
  };
  for (const entry of entries) {
    const candidate = candidates.get(entry);
    if (!candidate || candidate.group.differentAlt || candidate.group.pages.size < minimum
      || candidate.current.page === candidate.group.first.page) {
      flush();
      result.push(entry);
      continue;
    }
    const previous = pending.at(-1);
    if (previous && (previous.entry.endLine + 1 !== entry.startLine || previous.candidate.current.page !== candidate.current.page
      || previous.candidate.group.first.page !== candidate.group.first.page)) flush();
    pending.push({ entry, candidate });
  }
  flush();
  return result;
}
