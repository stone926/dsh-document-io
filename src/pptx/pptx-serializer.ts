import type { SlideProse } from '../grid-types.js';
import type { LineMarker } from '../line-marker.js';
import { inlineFlow } from '../office/inline-flow.js';
import { alignedColumnRow } from './pptx-aligned-columns.js';
import { codeReading } from './pptx-code-reading.js';
import { spatialReading } from './pptx-spatial-reading.js';
import { shapeParagraphs } from '../office/shape-labels.js';
import { highlighted } from '../office/office-highlights.js';
import { compactScripts } from '../office/office-scripts.js';
import { accentReading } from '../office/office-row-colors.js';
import { objectCaption } from '../office/object-caption.js';
import { escapeLine } from '../line-escape.js';
import { furniturePrefix } from './pptx-furniture.js';
import type { PptxBounds, PptxItem, PptxPage, PptxText } from './pptx-types.js';

const RESERVED_MARKER = /^[^\S\n]*\[(?:page|slide|sheet|workbook|formula|table|image|crop|floating image|glyph image|figure|3D model preview|repeated figures?|media|textbox|text box overlay|labels|drawing|\d+ drawings|chart|diagram|overlay|callouts|brace layout|column|row|left labels|right|connections|embedded|header|footer|date|equation|comment|footnote|endnote|notes?|small|code|continued|cell r\d+c\d+|no extracted text|visual-only|covered shape|positioned equation)\b/gim;
const MAX_LIST_INDENT = 12;

interface LineLocation {
  page: number;
  bbox?: PptxBounds;
  unit?: 'emu';
  coordinateOrigin?: 'TOPLEFT';
}

export interface PptxViewBlock {
  blockId: string;
  mergedBlockIds?: string[];
  prose?: SlideProse;
  slideDetail?: import('../grid-types.js').SlideDetail;
  slideDiagram?: import('../grid-types.js').LineBlock['slideDiagram'];
  alignedColumns?: import('../grid-types.js').AlignedColumns;
  locations: LineLocation[];
  label: PptxItem['label'] | 'slide_marker' | 'slide_notice';
  contentLayer: PptxItem['content_layer'];
  generated?: true;
  marker?: LineMarker;
  visualDetail?: true;
  previewText?: true;
  spatialPrefix?: string;
  sourceFurniture?: Record<string, unknown>;
}

interface ViewEntry { text: string; block: PptxViewBlock }

function expandTabs(line: string): string {
  if (!line.includes('\t')) return line;
  let result = '', column = 0;
  for (const scalar of line) {
    if (scalar === '\t') {
      const width = 4 - column % 4;
      result += ' '.repeat(width);
      column += width;
    } else {
      result += scalar;
      column++;
    }
  }
  return result;
}

function escapeMultiline(text: string): string {
  return text.replace(/\r\n?/g, '\n').split('\n').map(line => escapeLine(expandTabs(line), { embedded: true })).join('\n');
}

function itemEntry(item: PptxItem): ViewEntry | undefined {
  if (!item.self_ref) return;
  const block: PptxViewBlock = { blockId: item.self_ref, label: item.label, contentLayer: item.content_layer,
    locations: item.prov.map(source => ({ page: source.page_no,
      ...(source.bbox && { bbox: source.bbox, unit: 'emu', coordinateOrigin: 'TOPLEFT' }) })) };
  if (item.label === 'table') return { text: `[Table ${item.self_ref}]`, block };
  if (item.label === 'picture') {
    const prefix = item.equationPreview === 'partial' ? 'EquationPreview' : 'Figure';
    return { text: `[${prefix} ${item.self_ref}]`, block };
  }
  if (item.previewText) block.previewText = true;
  if (item.visualDetail || item.partlyOccluded || item.positionedOverText) block.visualDetail = true;
  if (item.diagram && item.diagram !== 'connection-note') block.slideDiagram = 'inline';
  if (item.media?.caption || block.slideDiagram) return { text: escapeMultiline(item.text), block };
  if (item.generated && item.slideDetail) block.slideDetail = item.slideDetail;
  if (item.generated) return { text: escapeMultiline(item.text), block: { ...block, generated: true } };
  if (item.prose && item.content_layer === 'body' && item.label === 'paragraph'
    && !item.positionedOverText && !item.partlyOccluded) block.prose = item.prose;
  const furniture = item.furniture;
  if (item.alignedColumns && !item.partlyOccluded && !item.positionedOverText && item.content_layer === 'body') {
    block.alignedColumns = item.alignedColumns;
  }
  const content = item.readingText ?? highlighted(item.text, item.highlights);
  let text = escapeMultiline(block.alignedColumns ? alignedColumnRow(block.alignedColumns) : compactScripts(content));
  if (!text.trim()) return;
  if (item.content_layer !== 'notes' && item.label !== 'list_item' && !text.includes('\n')) text = text.trim();
  text = text.replace(RESERVED_MARKER, match => '\\' + match);
  if (item.label !== 'title') text = text.replace(/^([^\S\n]*)(#{1,6}\s)/gm, '$1\\$2');
  if (item.label === 'title') text = '# ' + text;
  if (item.partlyOccluded) text = `[covered shape; text visibility unverified] ${text}`;
  if (item.positionedOverText) text = `[positioned equation; verify text association] ${text}`;
  if (item.label === 'list_item') {
    const depth = Math.max(0, Math.min(MAX_LIST_INDENT, (item.depth ?? 1) - 1));
    text = '  '.repeat(depth) + escapeMultiline(item.marker || '-') + ' ' + text;
  }
  if (item.content_layer === 'body' && !block.alignedColumns && !item.positionedOverText && !item.partlyOccluded) {
    text = accentReading(text, item.readingText ? undefined : item.accentColors);
  }
  if (item.content_layer === 'hidden') {
    const tag = item.hiddenReason === 'occluded' ? 'occluded shape'
      : item.hiddenReason === 'group-hidden' ? 'hidden group' : 'hidden shape';
    const caption = objectCaption(item.shapeName);
    const name = caption ? ' ' + JSON.stringify(escapeMultiline(caption.slice(0, 60))) : '';
    text = `[${tag}${name}] ${text}`;
  } else if (item.label === 'comment') text = '[comment] ' + (item.author ? escapeMultiline(item.author) + ': ' : '') + text;
  else if (item.content_layer === 'notes') text = '[notes] ' + text;
  if (furniture) {
    text = furniturePrefix(furniture) + text;
    block.sourceFurniture = furniture;
  }
  return { text, block };
}

function slideEntry(page: number, label: 'slide_marker' | 'slide_notice', suffix: string, text: string): ViewEntry {
  return { text, block: { blockId: `slide:${page}:${suffix}`, locations: [{ page }], label, contentLayer: 'body', generated: true,
    ...(label === 'slide_marker' && { marker: 'slide' as const }),
    ...(label === 'slide_notice' && { visualDetail: true }) } };
}

function mergeDrawingEntries(entries: readonly ViewEntry[]): ViewEntry {
  if (entries.length === 1) return entries[0]!;
  return {
    text: `[${entries.length} drawings]`,
    block: {
      ...entries[0]!.block,
      mergedBlockIds: entries.map(entry => entry.block.blockId),
      locations: entries.flatMap(entry => entry.block.locations),
    },
  };
}

// A diagram already carries the text of its connected shapes. Replace only
// standalone, exactly reproduced paragraphs, preserving their provenance.
function diagramParagraphs(page: PptxPage, members: readonly number[], items: readonly PptxItem[], suppressed: ReadonlySet<string>) {
  const included = new Set<PptxText>();
  const graph = page.shapeGraph;
  if (!graph || !members.length) return included;
  const endpoints = new Set(members);
  const labels = new Map(graph.nodes.filter(n => endpoints.has(n.id) && n.text).map(n => [n.sourceObject, n.text!.trim()]));
  const prefix = page.sourcePart + '#shape-';
  const candidates = new Map<string, PptxText[]>();
  for (const item of items) {
    if (item.label !== 'paragraph' || item.content_layer !== 'body' || item.generated || item.marker
      || item.partlyOccluded || item.positionedOverText
      || item.alignedColumns || item.highlights || item.visualDetail || item.previewText || suppressed.has(item.self_ref)) continue;
    const source = item.placedShape ?? item.sourceObject;
    if (!source?.startsWith(prefix)) continue;
    const end = source.indexOf('/', prefix.length);
    const key = end < 0 ? source : source.slice(0, end);
    if (!labels.has(key)) continue;
    const rows = candidates.get(key) ?? [];
    rows.push(item);
    candidates.set(key, rows);
  }
  for (const [key, rows] of candidates) {
    const parts = rows.map(item => (item.readingText ?? item.text).trim());
    if (parts.some(s => !s || /\s{2}|[\r\n"`]|<(?=[a-zA-Z!/])|#\w+;|%%|&(?=#|\w+;)/u.test(s))) continue;
    if (shapeParagraphs(parts) === labels.get(key)) for (const row of rows) included.add(row);
  }
  return included;
}

function inlineDiagram(page: PptxPage, items: readonly PptxItem[], suppressed: ReadonlySet<string>) {
  const merged: PptxText[] = [];
  const ordered = { items, merged };
  const diagram = items.find((item): item is PptxText => 'diagram' in item && item.diagram === 'connections');
  if (!diagram?.diagramMembers) return ordered;
  const included = diagramParagraphs(page, diagram.diagramMembers, items, suppressed);
  const rest: PptxItem[] = [], group: PptxItem[] = [];
  let insert: number | undefined;
  for (const item of items) {
    if (item.label === 'paragraph' && included.has(item)) {
      insert ??= rest.length;
      merged.push(item);
    } else if ('diagram' in item && (item.diagram === 'connections' || item.diagram === 'connection-note')) group.push(item);
    else rest.push(item);
  }
  if (insert === undefined) return ordered;
  rest.splice(insert, 0, ...group);
  return { items: rest, merged };
}

function normalizeComparableSlideText(text: string): string {
  return text
    .replace(/^#{1,6}\s+/gmu, '')
    .replace(/^\s*(?:[-*•·]|\d+[.)、])\s+/gmu, '')
    .replace(/\s+/gu, ' ')
    .trim();
}

export function* slideView(record: PptxPage, items: readonly PptxItem[], suppressed: ReadonlySet<string>, width = 2000): IterableIterator<ViewEntry> {
  const page = record.page_no, ordered = inlineDiagram(record, items, suppressed);
  yield slideEntry(page, 'slide_marker', 'marker', `[Slide ${page}]`);
  const drawingMarker = '[drawing]';
  const pendingDrawings: ViewEntry[] = [];
  let announced = false;
  const visible = ordered.items.filter(item => !item.self_ref || !suppressed.has(item.self_ref));
  const detail = visible.find((item): item is PptxText => 'slideDetail' in item && item.slideDetail?.field === 'relations');
  const labels = detail?.diagramMembers?.length ? diagramParagraphs(record, detail.diagramMembers, visible, suppressed) : undefined;
  const bodyNorm = normalizeComparableSlideText(
    visible
      .filter((item): item is PptxText => 'text' in item && item.content_layer === 'body' && !item.generated && typeof item.text === 'string')
      .map(item => item.readingText ?? item.text)
      .join('\n'),
  );
  const noteItems = visible.filter((item): item is PptxText => 'text' in item && item.content_layer === 'notes' && !item.generated && typeof item.text === 'string');
  const notesNorm = noteItems.length
    ? normalizeComparableSlideText(noteItems.map(item => item.readingText ?? item.text).join('\n'))
    : '';
  const collapseIdenticalNotes = Boolean(notesNorm.length >= 20 && bodyNorm.length >= 20 && notesNorm === bodyNorm);
  const collapsedNoteSet = collapseIdenticalNotes ? new Set<PptxItem>(noteItems) : undefined;
  let emittedCollapsedNote = false;
  const furniture = new Map<string, PptxItem[]>();
  const furnitureKey = (item: PptxItem) => item.content_layer === 'furniture' && item.furniture?.role
    ? JSON.stringify([item.furniture.role, item.text]) : undefined;
  for (const item of visible) {
    const key = furnitureKey(item);
    if (!key) continue;
    const copies = furniture.get(key) ?? [];
    copies.push(item);
    furniture.set(key, copies);
  }
  const rows = spatialReading(record, visible, width);
  for (const { item, prefix, joined, separator, layoutText, literal } of codeReading(rows, width, escapeMultiline)) {
    if (collapsedNoteSet?.has(item)) {
      if (!emittedCollapsedNote) {
        emittedCollapsedNote = true;
        const firstNote = noteItems[0]!;
        const entry = itemEntry(firstNote);
        if (entry) {
          if (pendingDrawings.length) {
            yield mergeDrawingEntries(pendingDrawings);
            pendingDrawings.length = 0;
          }
          const restNotes = noteItems.slice(1).map(n => itemEntry(n)).filter((e): e is ViewEntry => Boolean(e));
          if (restNotes.length) {
            entry.block.mergedBlockIds = restNotes.map(r => r.block.blockId);
            entry.block.locations = [...entry.block.locations, ...restNotes.flatMap(r => r.block.locations)];
          }
          entry.text = '[notes: identical to slide text]';
          announced = true;
          yield entry;
        }
      }
      continue;
    }
    const entry = itemEntry(item);
    if (!entry) continue;
    const key = furnitureKey(item);
    const copies = key ? furniture.get(key) : undefined;
    if (copies && copies[0] !== item) continue;
    if (joined || copies && copies.length > 1) {
      const parts = (joined ?? copies!).map(row => itemEntry(row)!);
      entry.block.mergedBlockIds = parts.slice(1).map(row => row.block.blockId);
      entry.block.locations = parts.flatMap(row => row.block.locations);
      if (joined) {
        delete entry.block.alignedColumns;
        delete entry.block.prose;
        entry.text = layoutText ?? parts.map((row, i) => !i || !separator || /[，。！？：；、]$/u.test(parts[i - 1]!.text)
          ? row.text : separator + row.text).join('');
      }
    }
    if (literal) {
      delete entry.block.prose;
      entry.text = literal;
    }
    if (prefix) {
      delete entry.block.alignedColumns;
      delete entry.block.prose;
      if (item.label === 'picture') entry.block.spatialPrefix = prefix;
      if (prefix.includes(' · verify symbols')) entry.block.visualDetail = true;
      entry.text = prefix + entry.text;
    }
    if ('diagram' in item && item.diagram === 'connections' && ordered.merged.length) {
      entry.block.mergedBlockIds = ordered.merged.map(row => row.self_ref);
      entry.block.locations = ordered.merged.flatMap(row => itemEntry(row)!.block.locations);
    }
    // Preserve label provenance before projection renumbers the selected
    // slides. Only a delivered detail can take over a plain, intact label.
    if (item.label === 'paragraph' && labels?.has(item) && !prefix && !joined && !literal && !layoutText
      && !item.accentColors?.some(Boolean) && !item.formulaColumnRows) entry.block.slideDiagram = 'label';
    if (entry.block.contentLayer !== 'hidden') announced = true;
    if (entry.block.generated && entry.block.label === 'object_marker' && entry.text === drawingMarker) {
      pendingDrawings.push(entry);
      continue;
    }
    if (pendingDrawings.length) {
      yield mergeDrawingEntries(pendingDrawings);
      pendingDrawings.length = 0;
    }
    yield entry;
  }
  if (pendingDrawings.length) yield mergeDrawingEntries(pendingDrawings);
  if (!announced) yield slideEntry(page, 'slide_notice', 'no-extracted-text', '[no extracted text]');
}

export function* viewLines(text: string, maxLineChars: number): IterableIterator<string> {
  for (const original of text.split('\n')) yield* inlineFlow(original, maxLineChars);
}
