import { readingOrder } from '../office/office-reading-order.js';
import { outlineReading } from '../office/outline-reading.js';
import type { SlideOutline } from './pptx-layout-types.js';
import { placedId } from './pptx-outlines.js';
import type { PptxPage } from './pptx-types.js';
import type { SpatialEntry } from './pptx-spatial-reading.js';

const free = ({ item, prefix, joined, layoutText }: SpatialEntry) => !prefix && !joined && !layoutText
  && item.content_layer === 'body' && (item.label === 'picture' && !item.ink && !item.equationPreview
    || item.label === 'paragraph' && !item.partlyOccluded && !item.generated && !item.prov[0]?.formulaLine
      && !item.alignedColumns && !item.marker && !item.positionedOverText);

function beside(frame: SlideOutline, row: SpatialEntry) {
  const { item } = row, b = item.prov[0]?.bbox;
  if (item.label !== 'paragraph' || !b || !free(row) || !item.text.trim() || item.text.length > 32) return false;
  const [, t, r, bottom] = frame.box;
  return Math.abs(r - b.l) <= 4 * 12700 && b.t >= t && b.b <= bottom && b.r > r
    && Math.abs(t + bottom - b.t - b.b) <= (bottom - t) * .25;
}

// Repeated, bordered labels aligned on both sides of one marked picture.
// Their position is evidence of a column but not a link to a specific box.
function sideLabels(page: PptxPage, entries: SpatialEntry[], owners: Map<number, SlideOutline[]>) {
  const graph = page.shapeGraph;
  if (!graph || !graph.nodes.some(n => n.overlay)) return entries;
  const groups = [...owners].filter(([, outlines]) => outlines.length >= 4 && outlines.every(o => o.over?.figure));
  if (groups.length !== 1) return entries;
  const [id, group] = groups[0]!;
  const picture = entries.find(row => row.item.label === 'picture' && placedId(row.item) === id);
  const bounds = picture?.item.prov[0]?.bbox;
  if (!picture || !bounds) return entries;
  const labels = new Map(graph.nodes.filter(n => n.text && n.border && group.some(mark => mark.name.startsWith(n.border + ' ')))
    .map(n => [n.id, n]));
  const columns: SpatialEntry[][] = [[], []];
  for (const row of entries) {
    const node = labels.get(placedId(row.item) ?? 0), box = node?.box;
    if (!node || !box || !free(row) || row.item.label !== 'paragraph' || row.item.text.trim() !== node.text
      || !/^[\p{L}\p{N} ._+-]{1,38}$/u.test(node.text) || row.item.highlights?.length
      || box[1] < bounds.t || box[3] > bounds.b) continue;
    if (box[2] < bounds.l) columns[0]!.push(row);
    else if (box[0] > bounds.r) columns[1]!.push(row);
  }
  const joined: SpatialEntry[] = [];
  for (const [i, rows] of columns.entries()) {
    if (rows.length < 2 || rows.length > 16 || rows.some(row => !row.item.prov[0]?.bbox)) return entries;
    const bbox = (row: SpatialEntry) => row.item.prov[0]!.bbox!;
    rows.sort((a, b) => bbox(a).t - bbox(b).t);
    const edge = i ? 'l' : 'r';
    if (rows.some((row, k) => Math.abs(bbox(row)[edge] - bbox(rows[0]!)[edge]) > 4 * 12700
      || k && bbox(row).t < bbox(rows[k - 1]!).b)) return entries;
    joined.push({ item: rows[0]!.item, joined: rows.map(row => row.item),
      layoutText: '[' + (i ? 'right' : 'left') + ' labels ↓] ' + rows.map(row =>
        'text' in row.item ? row.item.text.trim() : '').join(' · ') });
  }
  const callouts = entries.filter(row => 'diagram' in row.item && row.item.diagram && row.item.diagram !== 'outline');
  if (!callouts.some(row => 'text' in row.item && row.item.text.startsWith('[Callouts'))) return entries;
  const absorb = new Set([...callouts, ...columns.flat()]);
  return entries.flatMap(row => row === picture ? [picture, ...callouts, ...joined] : absorb.has(row) ? [] : [row]);
}

// Preserve the source words. In particular a frame covering a portion of
// a paragraph is associated with the block, never a guessed word in it.
export function outlineEntries(page: PptxPage, entries: SpatialEntry[]): SpatialEntry[] {
  if (!page.outlines?.length || entries.length > 512) return entries;
  const byId = new Map<number, SpatialEntry[]>();
  for (const row of entries) {
    const id = placedId(row.item);
    if (!id) continue;
    const list = byId.get(id) ?? [];
    list.push(row);
    byId.set(id, list);
  }
  // A placement border is bound to the picture or its formula, even
  // if the picture sits on a second, bigger image. Overlay ownership
  // continues to depend on geometry and paint order.
  const marks = page.outlines.filter(mark => !mark.pictureFrame).sort((a, b) => a.box[1] - b.box[1] || a.box[0] - b.box[0]);
  const owners = new Map<number, SlideOutline[]>();
  for (const mark of marks) {
    for (const id of mark.over ? [mark.over.id] : mark.around ?? []) {
      const group = owners.get(id) ?? [];
      group.push(mark);
      owners.set(id, group);
    }
  }
  for (const [id, group] of owners) {
    const rows = byId.get(id);
    if (!rows?.length || rows.some(row => !free(row) && !(row.item.label === 'list_item' && !row.item.generated
      && row.item.content_layer === 'body' && !row.prefix && !row.joined && !row.item.partlyOccluded))
      || group.some(m => !m.over)) continue;
    const labels = outlineReading(group.map(mark => ({ name: mark.name, position: mark.over!.position })));
    const text = labels.join(' · ') + (group.some(m => m.geometry === 'line') ? ' · verify symbols' : '');
    if (text.length <= 150) {
      rows[0]!.prefix = rows[0]!.item.label === 'picture' ? '[overlay · ' + text + '] ' : '[text box overlay · ' + text + ']\n';
    }
  }
  for (const mark of marks) {
    const members = mark.around;
    if (!members || members.some(id => owners.get(id)?.length !== 1 || byId.get(id)?.length !== 1)) continue;
    const rows = members.map(id => byId.get(id)![0]!);
    const image = rows.find(row => row.item.label === 'picture' && free(row));
    const caption = rows.find(row => (row.item.label === 'paragraph' || row.item.label === 'list_item')
      && row.item.content_layer === 'body' && !row.joined && !row.prefix && row.item.text.length <= 48);
    if (rows.length === 2 && image && caption && Math.abs(entries.indexOf(image) - entries.indexOf(caption)) === 1) {
      caption.prefix = '[' + mark.name + '] ';
      image.prefix = '  - ';
      const at = Math.min(entries.indexOf(image), entries.indexOf(caption));
      entries.splice(at, 2, caption, image);
      continue;
    }
    if (!rows.every(free)) continue;
    if (rows.length === 1) {
      rows[0]!.prefix = '[' + mark.name + '] ';
      continue;
    }
    // A single column of non-overlapping blocks inside one visible frame.
    const boxes = rows.map(row => row.item.prov[0]?.bbox);
    if (!boxes.every(b => b && b.r > b.l && b.b > b.t)) continue;
    const order = readingOrder(boxes.map(b => [b!.l, b!.t, b!.r, b!.b]), 'rows');
    if (order.some((i, n) => n && (boxes[i]!.t < boxes[order[n - 1]!]!.b
      || Math.abs(boxes[i]!.l - boxes[order[0]!]!.l) > (mark.box[2] - mark.box[0]) * .12))) continue;
    const side = entries.filter(row => !rows.includes(row) && beside(mark, row));
    const group = order.map(i => rows[i]!);
    if (group.some(row => row.item.label === 'picture')) continue;
    const at = Math.max(...group.map(row => entries.indexOf(row)));
    const first = Math.min(...group.map(row => entries.indexOf(row)));
    if (at - first >= group.length + 2 || entries.slice(first, at + 1).some(row => !free(row))) continue;
    group.forEach((row, i) => { row.prefix = (i ? '' : '[' + mark.name + ']\n') + '  - '; });
    // A picture above the frame may come later in the extractor's
    // column order. Keep it out of the space between the frame and note.
    const rest = entries.slice(at + 1);
    const above: SpatialEntry[] = [];
    if (side.length === 1) {
      const n = rest.indexOf(side[0]!);
      if (n >= 0 && n <= 2 && rest.slice(0, n).every(row => row.item.label === 'picture'
        && free(row) && (row.item.prov[0]?.bbox?.b ?? Infinity) <= mark.box[1])) {
        above.push(...rest.splice(0, n));
        side[0]!.prefix = '[right] ';
      }
    }
    const before = entries.slice(0, at).filter(row => !group.includes(row));
    let insert = before.length;
    const last = before.at(-1)?.item.prov[0]?.bbox;
    if (above.length && last && above.every(row => row.item.prov[0]!.bbox!.b <= last.t)) insert--;
    before.splice(insert, 0, ...above);
    entries = [...before, ...group, ...rest];
  }
  const result = sideLabels(page, entries, owners);
  for (const mark of page.outlines) {
    if (!mark.pictureFrame || !mark.around) continue;
    const rows = byId.get(mark.id);
    if (rows?.length === 1 && free(rows[0]!)) rows[0]!.prefix = '[' + mark.name + '] ';
  }
  return result;
}
