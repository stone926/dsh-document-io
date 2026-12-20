import type { SlideInventory } from '../office/object-coverage.js';
import type { ExtractedStructure } from '../resource-types.js';
import type { LineReplacement } from '../resource-projection.js';
import { PICTURE_REF, type FigureViewBlock } from './pptx-repeated-figures.js';
import { placedId } from './pptx-outlines.js';
import type { SlideProse } from '../grid-types.js';
import type { PptxPage, PptxPicture, PptxShapeNode, PptxStructure } from './pptx-types.js';
import { literalParagraph } from './pptx-positioned-math.js';

export const INLINE_PICTURE_MAPPING = 'source-inline-picture';
type Shape = SlideInventory['shapes'][number];

// A group is evidence of placement. Require the picture and paragraph
// to be its only members, with unique identities and no clipping.
function groupedPairs(page?: PptxPage) {
  const pairs = new Map<number, { frame: Shape; picture: Shape }>();
  const shapes = page?.inventory?.shapes;
  if (!shapes || shapes.length > 4096) return pairs;
  const members = new Map<number, Shape[]>(), seen = new Set<number>(), ambiguous = new Set<number>();
  for (const shape of shapes) {
    if (seen.has(shape.id)) ambiguous.add(shape.id);
    seen.add(shape.id);
    if (!shape.parent) continue;
    const group = members.get(shape.parent) ?? [];
    group.push(shape);
    members.set(shape.parent, group);
  }
  for (const [order, children] of members) {
    const group = shapes[order - 1];
    if (!group || group.order !== order || group.kind !== 'grpSp' || children.length !== 2
      || [group, ...children].some(s => s.id <= 0 || s.hidden || s.viewport !== 'inside' || ambiguous.has(s.id))) continue;
    const frame = children.find(s => s.kind === 'sp'), picture = children.find(s => s.kind === 'pic');
    if (frame && picture && frame.order < picture.order) pairs.set(frame.id, { frame, picture });
  }
  return pairs;
}

function inGap(frame: Shape, picture: Shape, left: string, right: string, spaces: number) {
  const a = frame.bounds, b = picture.bounds;
  if (!a || !b) return false;
  const height = a[3] - a[1], width = a[2] - a[0], h = b[3] - b[1], w = b[2] - b[0];
  if (height <= 0 || width < 4 * height || h < .42 * height || h > 1.15 * height
    || w <= 0 || w > .34 * width || b[0] < a[0] || b[2] > a[2]
    || Math.abs(b[1] + b[3] - a[1] - a[3]) > height * .42) return false;
  // The center must agree with the saved gap, allowing for East Asian
  // full-width characters, interword spacing and text box margins.
  const advance = (s: string) => Array.from(s).reduce((n, c) => n + (c === ' ' ? .28 : c < '\x80' ? .55 : 1), 0);
  const before = advance(left), after = advance(right), gap = spaces * .28;
  const pitch = width / (before + after + gap);
  return pitch <= 1.1 * height && pitch >= height * .38 && w >= .32 * gap * pitch && w <= 1.65 * gap * pitch
    && Math.abs((b[0] + b[2]) / 2 - a[0] - (before + gap / 2) * pitch) <= .8 * pitch;
}

// Bind at the point where both the selected XML and the final placement
// are available. The reading and animation targets consume this same range.
export function bindPictureGaps(page: PptxPage, structure: PptxStructure, leaves: Iterable<PptxShapeNode>) {
  if (!structure.pictures.some(pic => pic.plainPlacement) || !structure.texts.some(t => t.prose && / {4}/u.test(t.text))) return;
  const pairs = groupedPairs(page);
  if (!pairs.size) return;
  const nodes = new Map(Array.from(leaves, node => [node.shapeId, node]));
  const pictures = new Map<number, PptxPicture | undefined>();
  for (const image of structure.pictures) {
    const id = placedId(image);
    if (id) pictures.set(id, pictures.has(id) ? undefined : image);
  }
  for (const row of structure.texts) {
    const { prose, text } = row;
    if (!prose || row.content_layer !== 'body' || row.label !== 'paragraph' || row.generated || row.marker
      || row.highlights?.length || row.accentColors?.some(Boolean) || row.positionedOverText || row.prov[0]?.readingPosition
      || text.length > 256 || text !== text.trim() || /[<>\r\n\t\[\]`$\\]/u.test(text)) continue;
    const pair = pairs.get(prose.shape), node = nodes.get(prose.shape);
    if (!pair || !node?.gridTrusted || literalParagraph(node, row)?.count !== 1) continue;
    const image = pictures.get(pair.picture.id);
    if (!image?.plainPlacement || !image.sourceOrdinal || image.content_layer !== 'body' || image.previewName || image.equationPreview
      || image.ink || image.inkLayer || image.modelPreview) continue;
    const gaps = Array.from(text.matchAll(/(?<=\S) {4,}(?=\S)/gu));
    if (gaps.length !== 1) continue;
    const gap = gaps[0]!, start = gap.index!, end = start + gap[0].length;
    if (inGap(pair.frame, pair.picture, text.slice(0, start), text.slice(end), gap[0].length)) {
      prose.pictureGap = { ordinal: image.sourceOrdinal, start, end };
    }
  }
}

export function putPictureInGap(text: string, gap: NonNullable<SlideProse['pictureGap']>, label: string) {
  const right = text.slice(gap.end);
  return text.slice(0, gap.start) + ' ' + label + (/^[，。！？；、,.!?:;）)]/u.test(right) ? '' : ' ') + right;
}

// Use the published marker, preserving the same source ordinal, address
// and image reference. Only a one-line composition can replace both rows.
export function placeSlidePictures(entries: FigureViewBlock[], original: string[], raw: ExtractedStructure,
  replacements: Map<number, LineReplacement>, width: number) {
  for (let i = 1; i < entries.length; i++) {
    const a = entries[i - 1]!, b = entries[i]!;
    if (!a.prose?.pictureGap && !b.prose?.pictureGap) continue;
    const [text, image] = a.label === 'picture' ? [b, a] : [a, b];
    const gap = text.prose?.pictureGap;
    if (text.label !== 'paragraph' || !gap || image.label !== 'picture' || !text.blockId
      || a.endLine + 1 !== b.startLine || replacements.has(text.startLine) || image.spatialPrefix
      || [text, image].some(row => row.contentLayer !== 'body' || row.generated || row.mergedBlockIds
        || row.startLine !== row.endLine || row.visualDetail || row.previewText || row.slideDiagram)) continue;
    const number = text.locations?.[0]?.page;
    if (!number || number !== image.locations?.[0]?.page) continue;
    const match = PICTURE_REF.exec(image.blockId ?? '');
    const placed = match && raw.pictures?.[Number(match[1])];
    const marker = replacements.get(image.startLine);
    if (!placed || placed.sourceOrdinal !== gap.ordinal || !marker?.availableFigure || marker.lines.length !== 1) continue;
    const line = original[text.startLine - 1]!;
    if (!/^ {4,}$/u.test(line.slice(gap.start, gap.end))) continue;
    const joined = putPictureInGap(line, gap, marker.lines[0]!);
    if (joined.length > width) continue;
    replacements.set(text.startLine, { end: text.endLine, lines: [], markerOffset: 0 });
    replacements.set(image.startLine, { ...marker, lines: [joined], inlineText: text });
    i++;
  }
}
