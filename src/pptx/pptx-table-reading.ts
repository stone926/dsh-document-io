import type { TableReadingLine } from '../grid-types.js';
import { ref } from '../resource-projection-utils.js';
import type { ExtractedTable, ResourceReference } from '../resource-types.js';
import { displayRoute } from '../resource-uri.js';
import { PICTURE_REF } from './pptx-repeated-figures.js';

interface Published {
  imageRoute?: string;
  reason?: string;
}

export function projectSlideTableImages(
  source: ExtractedTable, table: ExtractedTable, directory: string, uri: (route: string) => string,
  publish: (index: number, tableDirectory?: string) => Published,
) {
  const registered = new Map<string, { occurrence: number; image: Published }>();
  const images = new Map<number, ResourceReference>();
  const cells = source.data?.table_cells ?? [];
  const grid = table.cellImageGrid && !table.visualOverlays?.length && !table.overlappingTables?.length
    && !table.formulaOverlaySources?.length;
  let unresolved = false;
  for (const [i, cell] of cells.entries()) {
    const destination = table.data?.table_cells?.[i];
    if (!cell.imageSources?.length || !destination) continue;
    // The projector owns the reading form. The source values and cell
    // identities remain available separately, including alongside artwork.
    const occurrences = new Map<number, Published>();
    destination.imageSources = cell.imageSources.map((item, index) => {
      const value = destination.imageSources?.[index] ?? item;
      const key = typeof item.picture === 'string' ? item.picture : undefined;
      const picture = key && PICTURE_REF.exec(key);
      if (!key || !picture) { unresolved = true; return value; }
      let pair = registered.get(key);
      if (!pair) {
        const occurrence = registered.size + 1;
        const image = publish(Number(picture[1]), grid ? directory : undefined);
        pair = { occurrence, image };
        registered.set(key, pair);
        const label = grid ? 'Source of table cell crops' : 'Cell image';
        images.set(occurrence, image.imageRoute ? ref(uri(image.imageRoute), label, 'image') :
          { label, uri: null, status: 'unavailable', inline: true, kind: 'image', reason: image.reason ?? 'Image unavailable' });
        if (table.cellImageGrid && image.imageRoute) table.cellImageRoute = image.imageRoute;
      }
      const { occurrence, image } = pair;
      occurrences.set(occurrence, image);
      if (!image.imageRoute) unresolved = true;
      return { ...value, occurrence, ...(image.imageRoute && { route: image.imageRoute }) };
    });
    if (!occurrences.size) continue;
    let text = destination.visualOnly ? '' : destination.text;
    const atoms = [...(destination.readingAtoms ?? [])];
    for (const [occurrence, image] of occurrences) {
      const marker = !image.imageRoute ? '[image unavailable]' : table.cellImageRoute ? '[crop]'
        : '[image ' + displayRoute(image.imageRoute, 'read_image') + ']';
      if (text && !/\s$/u.test(text)) text += ' ';
      const start = text.length;
      text += marker;
      atoms.push({ start, end: text.length, pictures: [occurrence] });
      if (image.imageRoute && !table.cellImageRoute) {
        (destination.inlineImages ??= []).push({ start, end: text.length, route: image.imageRoute });
      }
    }
    destination.text = text;
    destination.readingAtoms = atoms;
  }

  return {
    allLinked: !unresolved && images.size > 0,
    rows(attribution: readonly TableReadingLine[]) {
      const byLine = new Map<number, ResourceReference[]>();
      const seen = new Set<number>();
      for (const { line, pictures } of attribution) {
        seen.clear();
        for (const { occurrence, inline } of pictures ?? []) {
          const image = images.get(occurrence);
          if (!image || seen.has(occurrence)) continue;
          seen.add(occurrence);
          const refs = byLine.get(line) ?? [];
          refs.push({ ...image, inline, lines: [{ start: line, end: line }] });
          byLine.set(line, refs);
        }
      }
      if (table.cellImageRoute) {
        const image = images.values().next().value;
        if (image) byLine.set(1, [{ ...image, lines: [{ start: 1, end: 1 }] }]);
      }
      return byLine;
    },
  };
}
