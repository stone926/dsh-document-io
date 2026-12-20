import type { ExtractedStructure, PreparedPicture } from '../resource-types.js';
import { PICTURE_REF, type FigureViewBlock } from './pptx-repeated-figures.js';

// The worker writes optional layers after ordinary pictures. Fold source
// lines only when the published layer and all its inputs survived. Keep
// the component resources addressable at their own source ordinals.
export function foldInkFigures(entries: FigureViewBlock[], raw: ExtractedStructure, prepared: ReadonlyMap<number, PreparedPicture>) {
  if (!raw.pictures?.some(p => p.inkLayer)) return entries;
  const candidates = new Map<string, { index: number; at: number }>();
  for (const [at, entry] of entries.entries()) {
    if (entry.label !== 'picture' || entry.contentLayer === 'hidden' || entry.repeatedFigures || entry.spatialPrefix) continue;
    const match = PICTURE_REF.exec(entry.blockId ?? '');
    if (!match) continue;
    const index = Number(match[1]), picture = raw.pictures[index], page = picture?.prov?.[0]?.page_no;
    if (page && picture?.sourceOrdinal && prepared.get(index)?.evidenceKind === 'embedded-asset') {
      candidates.set(page + '/' + picture.sourceOrdinal, { index, at });
    }
  }
  const result = entries.slice();
  for (const [index, picture] of raw.pictures.entries()) {
    const layer = picture.inkLayer, page = picture.prov?.[0]?.page_no;
    if (!layer || !page || !picture.self_ref || prepared.get(index)?.evidenceKind !== 'embedded-asset') continue;
    const members = layer.members.flatMap(n => candidates.get(page + '/' + n) ?? []);
    if (members.length < 2 || members.length !== layer.members.length) continue;
    const first = layer.background ? members[0]!.at : Math.min(...members.map(m => m.at));
    for (const { index: source, at } of members) {
      const entry = result[at]!;
      result[at] = at !== first ? { ...entry, inkSource: { source, folded: true } } : {
        ...entry, inkSource: { source, folded: false }, blockId: picture.self_ref, generated: true,
        mergedBlockIds: members.map(m => entries[m.at]!.blockId!),
        locations: members.flatMap(m => entries[m.at]!.locations ?? []),
      };
    }
  }
  return result;
}
