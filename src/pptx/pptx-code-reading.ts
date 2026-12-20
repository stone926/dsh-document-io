import { placedId } from './pptx-outlines.js';
import type { SpatialEntry } from './pptx-spatial-reading.js';
import type { PptxText } from './pptx-types.js';

function source(entry: SpatialEntry) {
  const { item, prefix, joined, layoutText } = entry;
  if (item.content_layer !== 'body' || item.label !== 'paragraph' || item.generated || item.marker || item.diagram
    || item.alignedColumns || item.highlights?.length || item.visualDetail || item.previewText || item.readingText
    || item.positionedOverText || item.partlyOccluded || item.prov[0]?.readingPosition || item.prov[0]?.formulaLine
    || joined || layoutText || prefix && !prefix.startsWith('[text box overlay · ')
    || !item.text.trim() || item.text.length > 2048 || /[\r\n]|<\/?(?:sub|sup|mark)>|`{3}|~{3}/u.test(item.text)
    || item.accentColors?.some(Boolean) && /[\p{L}\p{N}]/u.test(item.text)) return;
  return placedId(item);
}

function code(lines: string[]) {
  const trimmed = lines.map(line => line.trim());
  let statements = 0, open = 0, closed = 0, calls = 0, assignments = 0, comments = 0;
  for (const line of trimmed) {
    if (/^[\p{L}_][\p{L}\p{N}_]*(?:\s+[\p{L}_][\p{L}\p{N}_]*)?\s*=(?!=)/u.test(line)) assignments++;
    if (/[\p{L}\d_]+\s*\(.*\)/u.test(line)) calls++;
    if (/[;；]\s*(?:(?:\/\/|%).*)?$/u.test(line)) statements++;
    if (/[;；]\s*%/u.test(line)) comments++;
    if (line.endsWith('{')) open++;
    if (/^\}[;,]?$/u.test(line)) closed++;
  }
  if (statements >= 3 && comments >= 2 && calls && assignments >= 2) return true;
  return open && closed && calls && statements >= 2 && lines.some(line => /^(?: {2,}|\t)\S/u.test(line));
}

// Captions can occupy the first paragraph of a code frame. A declaration
// followed by the opening brace anchors the start, even with an inline brace.
function declarationStart(lines: string[]) {
  for (let i = 0; i < Math.min(lines.length, 4); i++) {
    const value = lines[i]!.trim();
    if (/^(?:[A-Za-z_]\w*\s+){1,5}[*&]?\w+\s*\([^{};]*\)\s*\{?$/u.test(value)
      && (value.endsWith('{') || lines[i + 1]?.trim() === '{')) return i;
    if (!value || value.length > 128 || /^[#/%@*]|[{};=]|(?:\/\/|\/\*)/u.test(value)) break;
  }
  return 0;
}

// Consecutive source paragraphs keep their individual locations and search
// boundaries. Only the visible projection gains indentation and fences.
export function* codeReading(entries: Iterable<SpatialEntry>, width: number, escape: (text: string) => string) {
  let group: SpatialEntry[] = [], id: number | undefined;
  function* flush() {
    if (group.length < 3 || group.length > 300) { yield* group; return; }
    const all = group.map(row => escape((row.item as PptxText).text).trimEnd());
    const first = declarationStart(all), lines = all.slice(first);
    if (!code(lines)) { yield* group; return; }
    const fence = width >= 7 && lines.every(line => line.length <= width);
    if (!fence && lines.some(line => /^\s*[[#]/u.test(line))) { yield* group; return; }
    yield* group.slice(0, first);
    for (const [i, row] of group.slice(first).entries()) {
      yield { ...row, literal: (fence && !i ? '```text\n' : '') + lines[i]! + (fence && i === lines.length - 1 ? '\n```' : '') };
    }
  }
  for (const row of entries) {
    const key = source(row);
    if (!key || key !== id || row.prefix) {
      if (group.length) yield* flush();
      group = [];
      id = key;
    }
    if (key) group.push(row);
    else yield row;
  }
  if (group.length) yield* flush();
}
