import { createHash } from 'node:crypto';
import { aborted, DocumentError } from '../errors.js';
import { requireSharp } from '../image/sharp-runtime.js';
import type { DocumentConfig, RenderResult } from '../service-types.js';
import type { ImageResource, ExtractedTable } from '../resource-types.js';
import type { SlideInventory } from '../office/object-coverage.js';
import type { PptxPage, PptxBox, PptxBounds } from './pptx-types.js';

export interface SlideRegion {
  page: number;
  sourceObject: string;
  width: number;
  height: number;
  bounds: PptxBox;
  overlay: boolean;
}

// A table's local ordinal is not a shape ID. Use its original provenance,
// require one matching instance in this slide, and keep the source viewport.
type Frame = SlideInventory['shapes'][number];

export function tableImageResolver(pages: Record<string, unknown> | undefined) {
  const indexed = new Map<number, Map<string, Frame | null>>();
  return (table: ExtractedTable, number: number): ImageResource | undefined => {
    const page = pages?.[number] as PptxPage | undefined;
    if (!page?.sourcePart || !page.inventory || page.page_no !== number || !table.sourceObject) return;
    let frames = indexed.get(number);
    if (!frames) {
      frames = new Map();
      for (const shape of page.inventory.shapes) {
        const key = page.sourcePart + '#shape-' + shape.id + '/table';
        frames.set(key, frames.has(key) ? null : shape);
      }
      indexed.set(number, frames);
    }
    const instance = frames.get(table.sourceObject);
    if (instance) return tableImageRecipe(table, page, instance);
  };
}

function tableImageRecipe(table: ExtractedTable, page: PptxPage, instance: Frame): ImageResource | undefined {
  const number = page.page_no;
  if (!page.size || !table.geometryTrusted || table.prov?.length !== 1) return;
  const position = table.prov[0]!;
  const box = position.bbox as PptxBounds | undefined;
  if (position.page_no !== number || !box || box.coord_origin !== 'TOPLEFT') return;
  const { width, height } = page.size;
  const { l, t, r, b } = box;
  if (![width, height, l, t, r, b].every(Number.isFinite) || width <= 0 || height <= 0
    || l < 0 || t < 0 || r > width || b > height || l >= r || t >= b) return;
  const source = table.sourceObject;
  if (!source) return;
  const bounds: PptxBox = [l, t, r, b];
  const tableGroup = instance.kind === 'tableGroup' && table.reconstruction?.method === 'shape-grid';
  if (!Number.isSafeInteger(instance.id) || instance.id <= 0 || instance.hidden || !tableGroup && instance.kind !== 'graphicFrame'
    || instance.viewport !== 'inside' || !bounds.every((value, index) => value === instance.bounds?.[index])) return;
  const overlay = !!(table.overlappingTables?.length || table.visualOverlays?.length || table.formulaOverlaySources?.length);
  const slideRegion = { page: number, sourceObject: source, bounds, width, height, overlay };
  return { type: 'image', page: number, slideRegion, evidenceKind: 'page-crop', selection: 'table region on slide ' + number };
}

export function regionPixels(region: SlideRegion, width: number, height: number) {
  const [l, t, r, b] = region.bounds;
  const scaleX = width / region.width, scaleY = height / region.height;
  // The renderer may round either dimension up to a whole pixel.
  if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || l < 0 || t < 0 || r > region.width || b > region.height
    || l >= r || t >= b || ![scaleX, scaleY, l, t, r, b].every(Number.isFinite) || scaleX <= 0 || scaleY <= 0
    || Math.abs(scaleX - scaleY) > 1 / region.width + 1 / region.height) return;
  const left = Math.max(0, Math.floor(l * scaleX)), top = Math.max(0, Math.floor(t * scaleY));
  const right = Math.min(width, Math.ceil(r * scaleX)), bottom = Math.min(height, Math.ceil(b * scaleY));
  if (left >= right || top >= bottom) return;
  return { left, top, width: right - left, height: bottom - top };
}

export async function cropSlide(rendered: RenderResult, region: SlideRegion, config: DocumentConfig, signal?: AbortSignal): Promise<RenderResult> {
  aborted(signal);
  const px = regionPixels(region, rendered.width, rendered.height);
  if (rendered.page !== region.page || rendered.pageKind !== 'slide' || rendered.mapping !== 'source-order-and-render-count-verified'
    || !px) {
    throw new DocumentError('PAGE_MAPPING_UNAVAILABLE', 'The rendered slide could not be aligned to the table. Read the full slide image.',
      { stage: 'rasterize', reason: 'unverified-table-region' });
  }
  const sharp = requireSharp({ stage: 'render' }, signal);
  const source = sharp(rendered.image, { failOn: 'error', limitInputPixels: config.maxImagePixels });
  const data = await source.metadata();
  if (data.width !== rendered.width || data.height !== rendered.height) {
    throw new DocumentError('PAGE_MAPPING_UNAVAILABLE', 'The slide image does not match its reported dimensions.', { stage: 'rasterize' });
  }
  aborted(signal);
  const image = await source.extract(px).png().toBuffer();
  aborted(signal);
  if (image.length > config.maxImageBytes || image.length > config.maxArtifactBytes) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'The table image exceeds the image byte budget. Lower dpi.', { stage: 'rasterize' });
  }
  const parent = { width: rendered.width, height: rendered.height, sha256: createHash('sha256').update(rendered.image).digest('hex') };
  return { ...rendered, width: px.width, height: px.height, image,
    slideRegion: { ...px, parent, overlay: region.overlay, sourceObject: region.sourceObject } };
}
