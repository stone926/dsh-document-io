import { OFFICE_CROP_UNITS, planOfficeImageCrop, type OfficeImageCrop } from '../office/office-image-crop.js';
import type { XmlNode } from '../word/word-xml.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';
import { A, R, child, descendants, qattr, relativeRectangle } from './pptx-xml.js';
import type { PptxTable } from './pptx-types.js';

export interface TableFill extends Record<string, unknown> {
  part?: string;
  external?: boolean;
  relationshipId?: string | null;
  crop?: OfficeImageCrop;
  fillRect?: OfficeImageCrop;
  unresolvedPlacement?: true;
}

export function cellImages(cell: XmlNode, relationships: ReadonlyMap<string, XlsxRelationship>): TableFill[] {
  const images: TableFill[] = [];
  const fill = child(child(cell, A, 'tcPr'), A, 'blipFill');
  for (const blip of descendants(cell, A, 'blip')) {
    const embed = qattr(blip, R, 'embed'), relId = embed || qattr(blip, R, 'link');
    const relation = relId ? relationships.get(relId) : undefined;
    const image: TableFill = { relationshipId: relId ?? null,
      ...(relation && { part: relation.part ?? relation.target, external: relation.external }) };
    const crop = relativeRectangle(child(fill, A, 'srcRect'));
    const fillRect = relativeRectangle(child(child(fill, A, 'stretch'), A, 'fillRect'));
    if (!embed || child(fill, A, 'blip') !== blip || child(fill, A, 'tile') || crop === null || fillRect === null) {
      image.unresolvedPlacement = true;
    } else {
      if (crop) image.crop = crop;
      if (fillRect) image.fillRect = fillRect;
    }
    images.push(image);
  }
  return images;
}

function axis(sizes: number[] | undefined, count: number) {
  if (sizes?.length !== count || !sizes.length) return;
  const stops = [0];
  for (const value of sizes) {
    const next = stops.at(-1)! + value;
    if (value <= 0 || !Number.isSafeInteger(next)) return;
    stops.push(next);
  }
  const scale = OFFICE_CROP_UNITS / stops.at(-1)!;
  return (index: number, span: number, first: number, last: number) => {
    const left = stops[index]! * scale, right = stops[index + span]! * scale;
    // Saved table pictures often include margins and rounded row heights.
    // Each boundary must stay within a quarter cell of its own grid line.
    const tolerance = Math.min((right - left) / 4, Math.min(sizes[index]!, sizes[index + span - 1]!) * scale / 4);
    return Math.abs(first - left) <= tolerance && Math.abs(last - right) <= tolerance;
  };
}

// A single bitmap may be stretched past the cell edges so that each cell
// shows only its corresponding part of a table. A shared part alone is not
// enough (e.g. the same logo placed in several cells).
export function hasTableImageGrid(table: PptxTable): boolean {
  if (!table.geometryTrusted || (table.imageCells?.length ?? 0) < 2) return false;
  const x = axis(table.columnWidths, table.data.num_cols), y = axis(table.rowHeights, table.data.num_rows);
  if (!x || !y) return false;
  const size = OFFICE_CROP_UNITS;
  const positions = new Set<string>();
  let part: string | undefined;
  for (const cell of table.data.table_cells) {
    if (!cell.imageSources?.length) continue;
    const source = cell.imageSources[0] as TableFill;
    if (cell.imageSources.length !== 1 || !source.part || source.external || source.unresolvedPlacement
      || !source.relationshipId || !source.crop && !source.fillRect || part && source.part !== part) return false;
    part = source.part;
    const visible = planOfficeImageCrop(size, size, source.crop,
      { maxImagePixels: size * size, maxImageDimension: size }, source.fillRect);
    if (!visible || !x(cell.start_col_offset_idx, cell.col_span, visible.x1, visible.x2)
      || !y(cell.start_row_offset_idx, cell.row_span, visible.y1, visible.y2)) return false;
    positions.add(cell.start_row_offset_idx + ':' + cell.start_col_offset_idx);
  }
  return positions.size === table.imageCells!.length;
}
