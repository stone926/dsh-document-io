import { latexText, naryCommand, normalizeLatex } from '../office/office-math-latex.js';
import { compactScripts } from '../office/office-scripts.js';
import type { SlideInventory } from '../office/object-coverage.js';
import { placedId } from './pptx-outlines.js';
import type { SpatialEntry } from './pptx-spatial-reading.js';
import type { PptxBox, PptxPage, PptxText } from './pptx-types.js';

type Shape = SlideInventory['shapes'][number];
type Paragraph = SpatialEntry & { item: PptxText };
interface Part { row: Paragraph; x: number; y: number; width: number; height: number; plain: string }

function isParagraph(row: SpatialEntry): row is Paragraph {
  const item = row.item;
  return item.label === 'paragraph' && item.content_layer === 'body' && !row.prefix && !row.joined && !item.marker
    && !item.positionedOverText && !item.readingText && !item.partlyOccluded && !item.generated
    && !item.highlights?.length && !item.previewText && !item.prov[0]?.formulaLine && !item.alignedColumns
    && item.text.length <= 512 && !/[\n\r`\\$[\]#]/u.test(item.text);
}

function center(row: Paragraph, box: PptxBox): Part {
  const [l, t, r, b] = box;
  // sub/sup means a shift inside one text box. The positions of the
  // boxes themselves determine the limits relative to the operator.
  const plain = row.item.text.trim().replace(/^<(sub|sup)>([^<>]+)<\/\1>$/u, '$2').trim();
  return { row, plain, x: (r + l) / 2, y: (t + b) / 2, width: r - l, height: b - t };
}

interface Operator {
  glyph: Part;
  members: Part[];
  variable: string;
  latex: string;
}

function operator(parts: Part[]): Operator | undefined {
  if (parts.length !== 3) return;
  const [upper, glyph, lower] = parts.sort((a, b) => a.y - b.y) as [Part, Part, Part];
  const command = naryCommand(glyph.plain);
  const sub = /^([a-zA-Z])\s*=\s*([+\-−]?\d{1,6}|[a-zA-Z])$/u.exec(lower.plain);
  if (!command || !sub || !/^[a-zA-Z∞]$|^\d{1,6}$/u.test(upper.plain)) return;
  for (const item of [upper, lower]) {
    const gap = Math.abs(item.y - glyph.y) / glyph.height;
    if (item.height > glyph.height || Math.abs(item.x - glyph.x) > glyph.width * .3 || gap < .42 || gap > 1.5) return;
  }
  const variable = sub[1]!, start = sub[2]!.replace('−', '-');
  return { glyph, members: parts, variable, latex: '\\' + command + '_{' + variable + '=' + start + '}^{' + latexText(upper.plain) + '}' };
}

interface Plan { row: Paragraph; text: string; members: Paragraph[] }

function fit(rows: Paragraph[], box: PptxBox, operators: Operator[]) {
  if (!rows.length || rows.length > 32 || operators.length > 32 || rows.some(row => row.item.accentColors?.some(Boolean))) return;
  const result: Plan[] = [];
  const pitch = (box[3] - box[1]) / rows.length;
  let used = 0;
  for (const [i, row] of rows.entries()) {
    const text = row.item.text;
    const slots = [...text.matchAll(/(?:^|(?<=\S)) {4,}([A-Za-z])<sub> *([a-zA-Z]) *<\/sub>/gu)];
    const y = box[1] + pitch * (i + .5);
    const local = operators.filter(item => Math.abs(item.glyph.y - y) < pitch * .35).sort((a, b) => a.glyph.x - b.glyph.x);
    if (slots.length !== local.length) return;
    if (!local.length) continue;
    const members: Paragraph[] = [];
    let from = 0, output = '';
    for (const [n, item] of local.entries()) {
      const hole = slots[n]!, glyph = item.glyph, at = (glyph.x - box[0]) / (box[2] - box[0]);
      if (item.variable !== hole[2] || !(at > 0 && at < 1) || (!hole.index && at > .25)
        || n && glyph.x - local[n - 1]!.glyph.x <= glyph.width * .75) return;
      const math = normalizeLatex(item.latex + ' ' + hole[1] + '_' + item.variable).text;
      output += text.slice(from, hole.index!) + (hole.index ? ' ' : '') + '$' + math + '$';
      from = hole.index! + hole[0].length;
      members.push(...item.members.map(part => part.row));
    }
    used += local.length;
      result.push({ row, text: compactScripts((output + text.slice(from)).trim()), members });
  }
  if (operators.length === used) return result;
}

// Preserve each source item. Only a complete three-child operator group
// with one sibling containing matching indexed operands can be folded.
export function operatorGroups(page: PptxPage, entries: SpatialEntry[]) {
  const shapes = page.inventory?.shapes;
  if (!shapes || shapes.length > 2048 || entries.length > 512
    || !entries.some(e => isParagraph(e) && naryCommand(e.item.text.trim()))) return entries;
  const children = new Map<number, Shape[]>(), seen = new Set<number>(), duplicate = new Set<number>();
  for (const s of shapes) {
    if (seen.has(s.id)) duplicate.add(s.id);
    seen.add(s.id);
    if (!s.parent) continue;
    const list = children.get(s.parent) ?? [];
    list.push(s);
    children.set(s.parent, list);
  }
  const byShape = new Map<number, SpatialEntry[]>();
  for (const row of entries) {
    const id = placedId(row.item);
    if (!id || duplicate.has(id)) continue;
    const list = byShape.get(id) ?? [];
    list.push(row);
    byShape.set(id, list);
  }
  const gone = new Set<SpatialEntry>();
  for (const siblings of children.values()) {
    const operators: Operator[] = [];
    for (const shape of siblings) {
      if (shape.kind !== 'grpSp' || shape.hidden) continue;
      const group = children.get(shape.order);
      if (group?.length !== 3) continue;
      const parts: Part[] = [];
      for (const child of group) {
        const rows = byShape.get(child.id), box = child.bounds;
        if (child.hidden || child.kind !== 'sp' || !box || child.viewport === 'outside' || box[0] >= box[2] || box[1] >= box[3]
          || rows?.length !== 1 || !isParagraph(rows[0]!)) break;
        parts.push(center(rows[0]!, box));
      }
      const item = operator(parts);
      if (item) operators.push(item);
    }
    if (!operators.length) continue;
    const candidates: Plan[][] = [];
    for (const shape of siblings) {
      const rows = byShape.get(shape.id);
      if (shape.hidden || !shape.bounds || shape.kind !== 'sp' || !rows?.every(isParagraph)) continue;
      const plans = fit(rows, shape.bounds, operators);
      if (plans) candidates.push(plans);
    }
    if (candidates.length !== 1) continue;
    for (const { row, text, members } of candidates[0]!) {
      row.layoutText = text;
      row.joined = [row.item, ...members.map(m => m.item)];
      for (const member of members) gone.add(member);
    }
  }
  return gone.size ? entries.filter(row => !gone.has(row)) : entries;
}
