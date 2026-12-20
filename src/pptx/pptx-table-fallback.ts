import { A, A14, P, child, children, descendants, get, isXml, xmlInteger } from './pptx-xml.js';
import { hasTableImageGrid } from './pptx-table-images.js';
import { nativeTable } from './pptx-tables.js';
import type { PptxTable } from './pptx-types.js';
import type { XmlNode } from '../word/word-xml.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';

const attribute = (node: XmlNode | undefined, key: string) => xmlInteger(get(node, key));
function frame(shape: XmlNode) {
  const id = attribute(child(child(shape, P, 'nvGraphicFramePr'), P, 'cNvPr'), 'id');
  const transform = child(shape, P, 'xfrm');
  if (!id || id < 0 || !transform || ['rot', 'flipH', 'flipV'].some(k => get(transform, k))) return;
  const off = child(transform, A, 'off'), ext = child(transform, A, 'ext');
  const bounds = [attribute(off, 'x'), attribute(off, 'y'), attribute(ext, 'cx'), attribute(ext, 'cy')];
  if (!bounds.every(Number.isSafeInteger) || !(bounds[2]! > 0 && bounds[3]! > 0)) return;
  const data = child(child(shape, A, 'graphic'), A, 'graphicData');
  const table = child(data, A, 'tbl');
  if (table && data?.children.length === 1) return { id, bounds, table };
}

function sameCell(a: XmlNode, b: XmlNode) {
  if (['gridSpan', 'rowSpan', 'hMerge', 'vMerge'].some(key => get(a, key) !== get(b, key))) return false;
  const has = (n: XmlNode, ns: string, kind: string) => !descendants(n, ns, kind).next().done;
  if (has(a, A, 'blip') || has(b, A14, 'm')) return false;
  const math = has(a, A14, 'm');
  if (math !== has(b, A, 'blip')) return false;
  const text = (node: XmlNode) => [...descendants(node, A, 't')].map(t => t.text).join('').trim();
  return math ? !text(b) : text(a) === text(b);
}

// Bind only a matching alternate grid. The selected branch still supplies
// the reading, including every live formula and cell value.
export function matchingTableFallback(choice: XmlNode, fallback: XmlNode) {
  const [shape, extra] = choice.children, [preview, other] = fallback.children;
  if (extra || other || !isXml(shape, P, 'graphicFrame') || !isXml(preview, P, 'graphicFrame')) return;
  const a = frame(shape), b = frame(preview);
  if (!a || !b || a.id !== b.id || a.bounds.some((n, i) => n !== b.bounds[i])) return;
  const columns = (table: XmlNode) => children(child(table, A, 'tblGrid'), A, 'gridCol').map(c => attribute(c, 'w'));
  const ac = columns(a.table), bc = columns(b.table);
  if (!ac.length || ac.length !== bc.length || ac.some((n, i) => n !== bc[i])) return;
  const rows = children(a.table, A, 'tr'), alternate = children(b.table, A, 'tr');
  if (!rows.length || rows.length !== alternate.length) return;
  for (const [i, row] of rows.entries()) {
    // The live height can be zero (automatic) or a minimum. The
    // alternate branch carries the heights used to draw its saved grid.
    const minimum = attribute(row, 'h'), height = attribute(alternate[i], 'h');
    if (minimum === undefined || height === undefined || minimum < 0 || height <= 0
      || height < minimum * 0.99) return;
    const original = children(row, A, 'tc'), saved = children(alternate[i], A, 'tc');
    if (original.length !== ac.length || saved.length !== ac.length || !original.every((c, j) => sameCell(c, saved[j]!))) return;
  }
  return { shape, preview: b.table };
}

export function tableFallbackImage(table: PptxTable, preview: XmlNode | undefined, relations: ReadonlyMap<string, XlsxRelationship>,
  fits: (id: string, ratio: number) => boolean) {
  if (!preview || !table.geometryTrusted || table.imageCells?.length) return;
  const alternate = nativeTable(preview, table.prov[0]!.page_no, null, table.sourceObject, true, relations);
  const cells = alternate.imageCells ?? [];
  const image = cells[0]?.imageSources?.[0];
  const id = image?.relationshipId;
  if (typeof id !== 'string') return;
  if (hasTableImageGrid(alternate)) return id;

  // Some alternate branches repeat the same unsliced raster only for
  // formula cells. Require a matching table aspect and multiple rows.
  if (new Set(cells.map(c => c.row)).size < 2 || cells.some(cell => {
    const sources = cell.imageSources, source = sources?.[0];
    return sources?.length !== 1 || source?.relationshipId !== id || source.external
      || source.unresolvedPlacement || source.crop || source.fillRect;
  })) return;
  function total(sizes?: number[]) {
    if (!sizes?.length || !sizes.every(n => n > 0)) return 0;
    const sum = sizes.reduce((a, b) => a + b, 0);
    return Number.isSafeInteger(sum) ? sum : 0;
  }
  const w = total(alternate.columnWidths), h = total(alternate.rowHeights);
  if (w && h && fits(id, w / h)) return id;
}
