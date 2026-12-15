import { OFFICE_CROP_UNITS, parseDrawingImageCrop, type OfficeImageCrop } from '../office/office-image-crop.js';
import { sourceXmlPath, xmlText } from './pptx-compat-tree.js';
import { placeholderOf, placeholderType, shapeNonvisual } from './pptx-placeholders.js';
import type { PptxBox } from './pptx-types.js';
import { A, P, R, child, get, isXml, qattr, xmlInteger } from './pptx-xml.js';
import type { XmlNode } from '../word/word-xml.js';

export interface ParagraphFallback { relationshipId: string; nodePath: number[]; fillRect?: OfficeImageCrop }

export function matchingParagraphFallback(choice: XmlNode, fallback: XmlNode): (ParagraphFallback & { shape: XmlNode }) | undefined {
  const [shape, extra] = choice.children, [preview, other] = fallback.children;
  if (extra || other || !isXml(shape, P, 'sp') || !isXml(preview, P, 'sp') || xmlText(preview).trim()) return;
  const shapeId = xmlInteger(get(child(shapeNonvisual(shape), P, 'cNvPr'), 'id'));
  if (!shapeId || shapeId !== xmlInteger(get(child(shapeNonvisual(preview), P, 'cNvPr'), 'id'))) return;
  const originalPlaceholder = placeholderOf(shape), previewPlaceholder = placeholderOf(preview);
  if (!originalPlaceholder || !previewPlaceholder || placeholderType(originalPlaceholder) !== placeholderType(previewPlaceholder)
    || (get(originalPlaceholder, 'idx') ?? '0') !== (get(previewPlaceholder, 'idx') ?? '0')) return;
  const locks = child(child(shapeNonvisual(preview), P, 'cNvSpPr'), A, 'spLocks');
  if (!['noMove', 'noResize', 'noTextEdit'].every(name => ['1', 'true'].includes(get(locks, name) ?? ''))) return;

  const originalProperties = child(shape, P, 'spPr'), previewProperties = child(preview, P, 'spPr');
  const fill = child(previewProperties, A, 'blipFill'), blip = child(fill, A, 'blip');
  const stretch = child(fill, A, 'stretch'), rect = child(stretch, A, 'fillRect');
  if (!originalProperties || originalProperties.children.length || originalProperties.attrs.length
    || !fill || previewProperties?.children.length !== 1 || fill.children.length !== 2 || !blip || blip.children.length
    || !rect || stretch?.children.length !== 1 || rect.children.length || qattr(blip, R, 'link')) return;
  const sides = ['l', 't', 'r', 'b'].map(name => get(rect, name));
  if (rect.attrs.length !== 2 * sides.filter(value => value !== undefined).length) return;
  const fillRect = parseDrawingImageCrop(sides, false);
  const relationshipId = qattr(blip, R, 'embed');
  if (relationshipId && fillRect !== null) return { shape, relationshipId, nodePath: sourceXmlPath(preview), fillRect };
}

interface RasterRows { width: number; height: number; rows: Uint8Array }
interface ParagraphSection { start: number; end: number; box: PptxBox }

export function paragraphSections(frame: PptxBox, expected: number, raster: RasterRows, peers: readonly PptxBox[], fillRect?: OfficeImageCrop):
  { sections: ParagraphSection[]; bands: [number, number][] } | undefined {
  const [left, frameTop, right, bottom] = frame;
  const [l, t, r, b] = fillRect ?? [0, 0, 0, 0];
  if (Math.max(Math.abs(l), Math.abs(r)) * raster.width > OFFICE_CROP_UNITS
    || Math.max(Math.abs(t), Math.abs(b)) * raster.height > OFFICE_CROP_UNITS) return;
  const width = (right - left) * (1 - (l + r) / OFFICE_CROP_UNITS);
  const height = (bottom - frameTop) * (1 - (t + b) / OFFICE_CROP_UNITS);
  const top = frameTop + (bottom - frameTop) * t / OFFICE_CROP_UNITS, scale = height / raster.height;
  if (width <= 0 || height <= 0 || Math.abs(raster.width * height / width - raster.height) > 1) return;
  const bands: [number, number][] = [];
  for (let y = 0; y < raster.height; y++) {
    if (!raster.rows[y]) continue;
    const band = bands.at(-1);
    if (band?.[1] === y) band[1]++;
    else bands.push([y, y + 1]);
    if (bands.length > expected) return;
  }
  if (bands.length !== expected || bands.some(([start, end]) => end - start < 2)) return;

  const sections: ParagraphSection[] = [];
  let first = 0;
  for (const [index, band] of bands.entries()) {
    const next = bands[index + 1];
    const min = top + (band[1] + 1) * scale;
    const max = next ? top + (next[0] - 1) * scale : Infinity;
    if (next && (next[0] - band[1] < Math.max(band[1] - band[0], next[1] - next[0])
      || !peers.some(peer => peer[1] >= min && peer[3] <= max))) continue;
    sections.push({ start: first, end: index + 1, box: [left, Math.floor(top + bands[first]![0] * scale), right, Math.ceil(top + band[1] * scale)] });
    first = index + 1;
  }
  if (sections.length > 1) return { sections, bands };
}
