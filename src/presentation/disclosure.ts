import { createHash } from 'node:crypto';
import type { ContentBlock } from '@deepseek-ai/dsh-llm';
import type { DocioNavigationValue, DocioTextValue, ReadingNote } from '../read-window-types.js';
import type { ImageReadResult } from '../resource-types.js';
import type { ViewResult } from '../view/result.js';
import { parseResourceUri } from '../resource-uri.js';
import { FORMULA_LEGEND_NOTE_CODE } from '../formula-legend.js';
import { deliveredNoticeKeys } from './disclosed.js';
import { isDocumentReading } from './header.js';
import { docioImageContent, effectiveImageMetrics } from './image.js';
import { renderNavigation } from './navigation.js';
import { noteLine } from './note-lines.js';
import { omittedLine } from './notes.js';
import { renderExplore } from './related.js';
import { renderText, shouldOmitHeader } from './text.js';
import { groupLines } from '../view/result.js';
import { renderView, shouldOmitViewHeader } from './view.js';

const renderedBlocksCache = new WeakMap<object, ContentBlock[]>();

/**
 * Cache the rendered ContentBlock[] for a structured result object so that
 * `output.render`, `output.presentationMeta`, and `disclosureRecord` share one
 * full render per tool invocation.
 */
export function cachedContentBlocks<T extends object>(
  value: T,
  render: (value: T) => ContentBlock[],
): ContentBlock[] {
  let blocks = renderedBlocksCache.get(value);
  if (!blocks) {
    blocks = render(value);
    renderedBlocksCache.set(value, blocks);
  }
  return blocks;
}

/** One legend line that was delivered; the tracker suppresses a repeat. */
export type DisclosureLegend = 'table' | 'formula' | 'recalcFormula';

/**
 * Structured record of everything one model-visible response disclosed. It is
 * stored as `meta.docio.disclosure`, persisted with the tool result, and read
 * back on replay and compaction instead of parsing the delivered text.
 */
export interface DisclosureRecord {
  mount: string;
  version?: number;
  /** Fingerprint of the rendered content blocks this record describes. */
  digest: string;
  /** The version-history help line was delivered. */
  help?: true;
  /** Routes whose base header block was delivered. */
  headers?: string[];
  /** Routes whose Explore line was delivered. */
  explores?: string[];
  /** Routes whose document-level note block was delivered in full. */
  notes?: string[];
  /** Reusable notice keys, attributed to the route they were rendered for. */
  notices?: { route?: string; keys: string[] }[];
  legends?: DisclosureLegend[];
  /** Delivered selected rows: merged spans and the last row number per route. */
  rows?: { route: string; spans: [number, number][]; last?: number }[];
  /** Image routes actually delivered, with their effective DPI. */
  images?: { route: string; dpi?: number }[];
}

const NOTICE_KEYS_LIMIT = 512;

/** Fingerprint of the delivered content blocks, covering text and image blocks. */
export function deliveryDigest(blocks: readonly ContentBlock[]): string {
  const hash = createHash('sha256');
  for (const block of blocks) {
    if (block.type === 'text') {
      hash.update('text\0');
      hash.update(block.text);
      hash.update('\0');
    } else if (block.type === 'image' && block.attachment) {
      hash.update('image\0');
      hash.update(String(block.attachment.attachmentId ?? ''));
      hash.update('\0');
    } else {
      hash.update('other\0');
    }
  }
  return hash.digest('base64url').slice(0, 22);
}

function spansOf(numbers: readonly number[]): [number, number][] {
  const spans: [number, number][] = [];
  let start = NaN;
  let previous = NaN;
  for (const number of numbers) {
    if (number === previous + 1) {
      previous = number;
      continue;
    }
    if (!Number.isNaN(start)) spans.push([start, previous]);
    start = number;
    previous = number;
  }
  if (!Number.isNaN(start)) spans.push([start, previous]);
  return spans;
}

function legendsFromNotes(notes: readonly ReadingNote[]): DisclosureLegend[] {
  const legends = new Set<DisclosureLegend>();
  for (const note of notes) {
    if (note.code === 'TABLE_COORDINATE_LEGEND') legends.add('table');
    else if (note.code === FORMULA_LEGEND_NOTE_CODE) {
      legends.add(note.params?.recalculated === true ? 'recalcFormula' : 'formula');
    }
  }
  return [...legends];
}

function noticeEntries(route: string | undefined, lines: Iterable<string>): { route?: string; keys: string[] }[] {
  const entries: { route?: string; keys: string[] }[] = [];
  for (const line of lines) {
    const keys = deliveredNoticeKeys(route, line, NOTICE_KEYS_LIMIT);
    if (keys.length) entries.push({ ...(route !== undefined ? { route } : {}), keys });
  }
  return entries;
}

function textNotices(value: DocioTextValue | DocioNavigationValue, showDocument: boolean): { route?: string; keys: string[] }[] {
  const lines: string[] = [];
  const explore = renderExplore(value.explore);
  if (explore) lines.push(explore);
  const diagnostics = omittedLine(value.omitted, showDocument && value.kind !== 'docio-search');
  if (diagnostics) lines.push(diagnostics);
  for (const note of value.notes) {
    if (note.code !== 'WORD_EXTERNAL_STORIES') continue;
    const text = noteLine(note);
    if (text) lines.push(text);
  }
  return noticeEntries(value.route, lines);
}

function textRecord(value: DocioTextValue | DocioNavigationValue): DisclosureRecord {
  const document = isDocumentReading(value);
  const showDocument = document && value.documentDisclosure !== 'compact';
  const hasHeader = value.kind !== 'docio-text' || !shouldOmitHeader(value, showDocument);
  const blocks = cachedContentBlocks(value, v => [{ type: 'text', text: v.kind === 'docio-text' ? renderText(v) : renderNavigation(v) }]);
  const record: DisclosureRecord = {
    mount: value.source.mount,
    ...(value.source.version !== undefined ? { version: value.source.version } : {}),
    digest: deliveryDigest(blocks),
  };
  if (value.versionHistoryHelp) record.help = true;
  if (document && hasHeader) {
    record.headers = [value.route];
    if (!value.omitted.notes) record.notes = [value.route];
  }
  if (document && value.explore?.length) record.explores = [value.route];
  const notices = textNotices(value, showDocument);
  if (notices.length) record.notices = notices;
  const legends = legendsFromNotes(value.notes);
  if (legends.length) record.legends = legends;
  if (value.kind === 'docio-text' && value.lines.length) {
    record.rows = [{
      route: value.route,
      spans: spansOf(value.lines.map(line => line.number)),
      last: value.lines.at(-1)!.number,
    }];
  }
  return record;
}

function viewRecord(value: ViewResult & { source: NonNullable<ViewResult['source']> }): DisclosureRecord {
  const groups = groupLines(value);
  const routes = groups.map(group => parseResourceUri(group.file_path).route);
  const blocks = cachedContentBlocks(value, v => [{ type: 'text', text: renderView(v) }]);
  const record: DisclosureRecord = {
    mount: value.source.mount,
    ...(value.source.version !== undefined ? { version: value.source.version } : {}),
    digest: deliveryDigest(blocks),
  };
  if (value.versionHistoryHelp) record.help = true;
  const single = groups.length === 1;
  if (single) {
    const group = groups[0]!;
    const route = routes[0]!;
    const docRoot = isDocumentReading({ source: value.source, route, part: group.part });
    if (docRoot) {
      if (!shouldOmitViewHeader(value, groups)) {
        record.headers = [route];
        if (value.documentDisclosure !== 'compact' && !group.omitted?.notes) {
          record.notes = [route];
        }
      }
      if (group.explore?.length) record.explores = [route];
    }
  }
  const notices: { route?: string; keys: string[] }[] = [];
  notices.push(...noticeEntries(single ? routes[0] : undefined, value.hints ?? []));
  for (const [index, group] of groups.entries()) notices.push(...noticeEntries(routes[index], group.hints));
  if (notices.length) record.notices = notices;
  const legends = legendsFromNotes(value.notes);
  if (legends.length) record.legends = legends;
  if (value.mode === 'text') {
    const rows: NonNullable<DisclosureRecord['rows']> = [];
    for (const [index, group] of groups.entries()) {
      if (!group.lines.length) continue;
      rows.push({
        route: routes[index]!,
        spans: spansOf(group.lines.map(line => line.number)),
        last: group.lines.at(-1)!.number,
      });
    }
    if (rows.length) record.rows = rows;
  }
  return record;
}

function imageRecord(value: ImageReadResult): DisclosureRecord {
  const blocks = cachedContentBlocks(value, docioImageContent);
  const record: DisclosureRecord = {
    mount: value.source.mount,
    ...(value.source.version !== undefined ? { version: value.source.version } : {}),
    digest: deliveryDigest(blocks),
  };
  if (value.versionHistoryHelp) record.help = true;
  if (!value.panels) {
    const images: NonNullable<DisclosureRecord['images']> = [];
    for (const item of value.images) {
      try {
        const route = parseResourceUri(item.resourceUri, { preferImage: true }).route;
        const { effectiveDpi } = effectiveImageMetrics(item.image, value.dpi);
        images.push({ route, ...(effectiveDpi !== undefined ? { dpi: effectiveDpi } : {}) });
      } catch { /* Ignore a truncated image location. */ }
    }
    if (images.length) record.images = images;
  }
  return record;
}

/** Structured disclosure facts for one successful document result; plain files have none. */
export function disclosureRecord(value: DocioTextValue | DocioNavigationValue | ViewResult | ImageReadResult): DisclosureRecord | undefined {
  if (value.kind === 'docio-image') return imageRecord(value);
  if (value.kind === 'docio-view') return value.source ? viewRecord(value as ViewResult & { source: NonNullable<ViewResult['source']> }) : undefined;
  return textRecord(value);
}
