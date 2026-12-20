import displayWidth from 'string-width';
import { A, P, child, children, get } from './pptx-xml.js';
import type { PptxBox, PptxShapeNode, PptxText } from './pptx-types.js';

export interface PlacedFormula {
  item: PptxText;
  box: PptxBox;
}

const height = (b: PptxBox) => b[3] - b[1];
const mid = (b: PptxBox) => (b[3] + b[1]) / 2;
const top = (a: PlacedFormula, b: PlacedFormula) => a.box[1] - b.box[1];
const reading = (item: PptxText) => item.readingText ?? item.text;

function trailing(row: PptxText, outer: PptxBox, inner: PptxBox, sameLine: boolean) {
  if (!/^[\p{Script=Han}\d，、：]{3,40}$/u.test(row.text)) return false;
  const h = height(outer), em = row.prose?.emuPerEm ?? h * .65;
  const letters = displayWidth(row.text) / 2;
  return (!sameLine || Math.abs(mid(inner) - mid(outer)) <= height(inner) / 4)
    && outer[2] - inner[2] <= h && inner[0] - outer[0] >= letters * em * .95
    && inner[0] - outer[0] <= (letters + 2) * em;
}

// A source paragraph followed by blank paragraphs reserves physical
// space. Keep displays on their own lines in that space. The next source
// paragraph remains a separate reading block, with its own provenance.
export function placedDisplays(node: PptxShapeNode, row: PptxText, entries: PlacedFormula[]) {
  if (!node.box || row.prose?.paragraph !== 1 || row.readingText || row.alignedColumns
      || !entries.length || entries.length > 12) return false;
  const body = child(node.element, P, 'txBody'), paragraphs = children(body, A, 'p');
  const first = paragraphs[0], align = get(child(first, A, 'pPr'), 'algn');
  if (!first || align && align !== 'l' || get(child(body, A, 'bodyPr'), 'vert') || !row.text.trim()) return false;
  const outer = node.box;
  let method = 'formula-at-right-edge';
  if (entries.length === 1) {
    if (paragraphs.length > 1 || reading(entries[0]!.item).includes('\n') || !trailing(row, outer, entries[0]!.box, true)) return false;
  } else {
    const next = paragraphs.findIndex((p, i) => i > 0 && children(p, A, 'r').some(r => child(r, A, 't')?.text.trim()));
    const space = next < 0 ? paragraphs.length : next;
    if (space < 2 || paragraphs.slice(1, space).some(p => p.children.some(n => !['pPr', 'endParaRPr', 'r'].includes(n.local)))) return false;
    const step = height(outer) / paragraphs.length;
    entries.sort(top);
    const lead = entries[0]!.box;
    if (next > 0 && /[:：]$/u.test(row.text)) {
      const left = lead[0], start = outer[1] + step;
      if (lead[3] > start + step / 4 || left < outer[0] + displayWidth(row.text) * step / 3
          || entries.some((e, i) => i && (Math.abs(e.box[0] - left) > step / 2 || e.box[1] < entries[i - 1]!.box[3]
            || e.box[3] > outer[1] + step * space))) return false;
      method = 'formulas-in-blank-paragraphs';
    } else {
      // A large formula at the right of a prompt and a separate
      // expression on the blank line below the prompt.
      const lower = entries[1]!.box;
      if (next > 0 || entries.length !== 2 || !row.prose.emuPerEm || !trailing(row, outer, lead, false)
          || lead[1] > outer[1] + step / 2 || lower[1] < outer[1] + step * .9 || lower[2] > lead[0]) return false;
      method = 'formula-beside-prompt';
    }
  }
  row.readingText = row.text.trimEnd() + ' ' + entries.map(e => reading(e.item)).join('\n');
  if (entries.some(e => e.item.previewText)) row.previewText = true;
  row.prov[0]!.readingPosition = { method,
    formulas: entries.map(({ item }) => ({ sourceObject: item.sourceObject, bbox: item.prov[0]?.bbox })) };
  return true;
}
