import { tableImageResolver } from './pptx-region.js';
import type { TableCell, LineBlock } from '../grid-types.js';
import type { ExtractedObject, ExtractedStructure, ExtractedTable } from '../resource-types.js';
import { IMAGE_RESOURCE_LEAF } from '../resource-uri.js';

const KINDS = ['texts', 'tables', 'pictures'] as const;
type Kind = typeof KINDS[number];
type SlideRecord = { kind: Kind; item: ExtractedObject | ExtractedTable };

export function slidePictureRoute(id: string): string | undefined {
  const match = /^slide:(\d+):pictures:(\d+)$/.exec(id);
  if (match) return `slides/${match[1]}/figures/${match[2]}/${IMAGE_RESOURCE_LEAF}`;
}

export class SlideObjects {
  private readonly ids = new Map<string, string>();
  private readonly ordinals = new Map<string, number>();
  private readonly mappedTables = new WeakMap<ExtractedTable, ExtractedTable>();
  private recordsByPage?: Map<number, SlideRecord[]>;
  readonly imageForTable: ReturnType<typeof tableImageResolver>;

  constructor(raw: ExtractedStructure) {
    this.imageForTable = tableImageResolver(raw.pages);
    for (const kind of KINDS) {
      const counts = new Map<number, number>();
      for (const [index, item] of (raw[kind] ?? []).entries()) {
        const slide = item.prov?.[0]?.page_no;
        if (slide === undefined) continue;
        const ordinal = (counts.get(slide) ?? 0) + 1;
        counts.set(slide, ordinal);
        const key = item.self_ref ?? `#/${kind}/${index}`;
        const sourceOrdinal = item.sourceOrdinal ?? ordinal;
        this.ids.set(key, `slide:${slide}:${kind}:${sourceOrdinal}`);
        if (item.sourceOrdinal !== undefined) this.ordinals.set(key, item.sourceOrdinal);
      }
    }
  }

  id(key: string): string { return this.ids.get(key) ?? key; }

  ordinal(key: string, fallback: number): number { return this.ordinals.get(key) ?? fallback; }

  private cell(source: TableCell & { textSource?: string; textSources?: string[] }): TableCell {
    const result = { ...source };
    if (result.sourceObject) result.sourceObject = this.id(result.sourceObject);
    if (result.textSource) result.textSource = this.id(result.textSource);
    if (result.textSources) result.textSources = result.textSources.map(source => this.id(source));
    if (result.formulaSource) result.formulaSource = this.id(result.formulaSource);
    if (result.imageSources?.length) {
      result.imageSources = result.imageSources.map(image => typeof image.picture === 'string'
        ? { ...image, picture: this.id(image.picture) } : image);
    }
    return result;
  }

  table(table: ExtractedTable): ExtractedTable {
    const previous = this.mappedTables.get(table);
    if (previous) return previous;
    const result = { ...table,
      ...(table.alternatePicture && { alternatePicture: this.id(table.alternatePicture) }),
      ...(table.self_ref && { self_ref: this.id(table.self_ref) }),
      ...(table.labelSources && { labelSources: table.labelSources.map(source => this.id(source)) }),
      ...(table.formulaSources && { formulaSources: table.formulaSources.map(source => this.id(source)) }),
      ...(table.formulaOverlaySources && { formulaOverlaySources: table.formulaOverlaySources.map(source => this.id(source)) }),
      ...(table.formulaPreviews && { formulaPreviews: table.formulaPreviews.map(preview => ({ ...preview, picture: this.id(preview.picture) })) }),
      ...(table.data?.table_cells && { data: { ...table.data, table_cells: table.data.table_cells.map(cell => this.cell(cell)) } }),
      ...(table.imageCells && { imageCells: table.imageCells.map(cell => ({ ...cell,
        ...(cell.sourceObject && { sourceObject: this.id(cell.sourceObject) }),
        ...(cell.imageSources?.length && { imageSources: cell.imageSources.map(image => typeof image.picture === 'string'
          ? { ...image, picture: this.id(image.picture) } : image) }) })) }),
    };
    this.mappedTables.set(table, result);
    this.mappedTables.set(result, result);
    return result;
  }

  private object(item: ExtractedObject): ExtractedObject {
    return item.self_ref ? { ...item, self_ref: this.id(item.self_ref) } : item;
  }

  structure(raw: ExtractedStructure): ExtractedStructure {
    return { ...raw,
      ...(raw.texts && { texts: raw.texts.map(item => this.object(item)) }),
      ...(raw.pictures && { pictures: raw.pictures.map(item => this.object(item)) }),
      ...(raw.tables && { tables: raw.tables.map(item => this.table(item)) }),
    };
  }

  records(raw: ExtractedStructure, page: number): SlideRecord[] {
    if (!this.recordsByPage) {
      const byPage = this.recordsByPage = new Map();
      for (const kind of KINDS) for (const item of raw[kind] ?? []) {
        const pages = new Set(item.prov?.map(location => location.page_no));
        for (const index of pages) {
          if (index === undefined) continue;
          let records = byPage.get(index);
          if (!records) byPage.set(index, records = []);
          records.push({ kind, item });
        }
      }
    }
    return (this.recordsByPage.get(page) ?? []).map(({ kind, item }) => ({
      kind, item: kind === 'tables' ? this.table(item as ExtractedTable)
        : this.object(item),
    }));
  }
}

export function standaloneSlidePictureCounts(raw: ExtractedStructure, blocks?: LineBlock[]) {
  const tablePictures = new Set<string>();
  for (const text of raw.texts ?? []) if (text.media?.previewPicture) tablePictures.add(text.media.previewPicture);
  for (const table of raw.tables ?? []) {
    if (table.alternatePicture) tablePictures.add(table.alternatePicture);
    for (const preview of table.formulaPreviews ?? []) tablePictures.add(preview.picture);
    for (const cell of table.imageCells ?? []) {
      for (const image of cell.imageSources ?? []) {
        if (typeof image.picture === 'string') tablePictures.add(image.picture);
      }
    }
    for (const cell of (table.data?.table_cells ?? []) as { imageSources?: Record<string, unknown>[] }[]) {
      for (const image of cell.imageSources ?? []) {
        if (typeof image.picture === 'string') tablePictures.add(image.picture);
      }
    }
  }
  const counts = new Map<number, number>();
  const active = new Set<string>();
  if (raw.pictures?.some(p => p.inkLayer)) {
    for (const block of blocks ?? []) if (block.label === 'picture' && block.blockId) active.add(block.blockId);
  }
  for (const picture of raw.pictures ?? []) {
    if (tablePictures.has(picture.self_ref ?? '') || picture.equationPreview && picture.equationPreview !== 'partial') continue;
    for (const page of new Set(picture.prov?.map(prov => prov.page_no))) {
      if (!page) continue;
      let increment = 1;
      if (picture.inkLayer) {
        const id = `slide:${page}:pictures:${picture.sourceOrdinal}`;
        if (!active.has(id)) continue;
        increment -= picture.inkLayer.members.length;
      }
      counts.set(page, (counts.get(page) ?? 0) + increment);
    }
  }
  return counts;
}

export function sourceSlideRecord(raw: ExtractedStructure, objects: SlideObjects, page: number) {
  return { representation: 'source-slide-records', slide: page, sourcePage: raw.pages?.[page], records: objects.records(raw, page) };
}
