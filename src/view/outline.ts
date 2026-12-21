import { formulaCaption } from '../office/formula-reading.js';
import { stripInlineMarkup } from './search-projection.js';
import { literalMatcher, matchRegex } from './search-window.js';
import type { Operation } from './find.js';
import { isEbook, isWord } from '../document-formats.js';
import type { ReadingLine } from '../read-window-types.js';
import { SCAN_CHUNK_LINES, type FrozenReading } from '../reading-navigation.js';
import { quote } from '../presentation/escape.js';
import { leadingExcerpt } from '../presentation/excerpt.js';
import { currentRecoveryMode } from '../recovery-policy.js';

const HEADING_NOTATION = /^#{1,6}[ \t]+/u;
const UNIT_MARKER = /^\[(?:page|slide|section|sheet)(?=\s|\]|:)/iu;
const PLACEHOLDER_SECTION_LABEL = /^(?:未知|无标题|unknown|untitled|section\s+\d+|chapter\s+\d+|cover|title\s*page)$/iu;
const ENTRY_CHARACTERS = 160;

export interface OutlineEntry extends ReadingLine {
  /** Complete entry text before display truncation. */
  fullText: string;
  /** Source-derived title/bookmark text used by outline search; synthetic markers and excerpts are excluded. */
  searchText?: string;
}

export type OutlineSearchOperation = Extract<Operation, { kind: 'literal' | 'regex' }>;

/** Whether a literal or regex operation matches the untruncated text of one outline entry. */
export function outlineEntryMatches(operation: OutlineSearchOperation, text: string): boolean {
  return operation.kind === 'literal'
    ? literalMatcher(operation.pattern, operation)(text) !== undefined
    : matchRegex(operation, text) !== undefined;
}

export function unitTitle(lines: readonly string[], start: number, end: number, heading?: (line: number) => boolean, style?: 'pdf' | 'word' | 'slide') {
  let first = { text: '', line: 0 };
  let fragment = first, fence = '';
  for (let n = start; n <= Math.min(lines.length, end); n++) {
    const raw = lines[n - 1]!.replace(HEADING_NOTATION, '').trim();
    if (fence) {
      if (raw === fence) fence = '';
      continue;
    }
    const flow = /^(`{3,})mermaid$/u.exec(raw);
    if (flow) { fence = flow[1]!; continue; }
    if (!raw || UNIT_MARKER.test(raw)
      || /^\[(?:figure|image|table|notes|embedded|graphics|animation|connections|schematic|visual-only page|no native text|masked graphics|\d+ (?:large )?(?:graphic|image|vector region)s?)\b/iu.test(raw)) continue;
    const titled = heading?.(n);
    if (first.line && !titled) continue;
    const text = stripInlineMarkup(raw, undefined, true, style).text.trim();
    if (!text) continue;
    if (titled) return { text, line: n };
    // Some diagrams place each letter or a single axis label on a separate line.
    if (!fragment.line) fragment = { text, line: n };
    if (!/[\p{L}\p{N}].*[\p{L}\p{N}]/u.test(text)) continue;
    first = { text, line: n };
    if (!heading) break;
  }
  if (!first.line) return fragment;
  return first;
}

/**
 * Outline entries with both the display text and the complete untruncated text.
 * `createOutline` projects the display view; outline-scoped search matches and
 * returns the complete entry text.
 */
export function createOutlineEntries(frozen: FrozenReading, options?: { allowImageGuidance?: boolean }) {
  const unitStarts = new Map(frozen.units?.spans.map(span => [span.startLine, span]));
  const landmarks = new Map<number, string[]>();
  for (const { line, label } of frozen.outlineLandmarks ?? []) {
    const labels = landmarks.get(line) ?? [];
    labels.push(label);
    landmarks.set(line, labels);
  }
  const titles = new Map<number, string>();
  for (const block of frozen.searchContext?.blocks ?? []) if (block.headingText) titles.set(block.startLine, block.headingText);
  const heading = (number: number) => frozen.headingStarts.has(number);
  const paged = frozen.units?.kind === 'page' || frozen.units?.kind === 'slide';
  const allowImageGuidance = options?.allowImageGuidance !== false;
  const entry = (number: number, text: string, fullText = text, searchText?: string): OutlineEntry =>
    ({ number, text, fullText, ...(searchText !== undefined ? { searchText } : {}) });
  const sourceLabel = (label: string | undefined) =>
    label && !/^(?:未知|无标题|unknown|untitled|section\s+\d+|chapter\s+\d+|cover|title\s*page)$/iu.test(label.trim()) ? label : '';

  let scanned = 0;
  return function* scan(offset: number, last = frozen.totalLines, allowedStart = 1): Generator<OutlineEntry | undefined> {
    if (!unitStarts.size && !landmarks.size && !frozen.headingStarts.size && isWord(frozen.source.format)
      && /^(?:(?:binary|review)\/)?reading\.txt$/u.test(frozen.route)) {
      for (let start = 1; start <= last; start += SCAN_CHUNK_LINES) {
        const end = Math.min(last, start + SCAN_CHUNK_LINES - 1);
        const first = unitTitle(frozen.lines, start, end, undefined, 'word');
        if (end < last) yield undefined;
        if (!first.line) continue;
        if (first.line >= offset) {
          yield entry(first.line, '[Body] ' + leadingExcerpt(first.text, ENTRY_CHARACTERS), '[Body] ' + first.text, first.text);
        }
        break;
      }
      return;
    }
    let titleLine = 0;
    for (let number = offset; number <= last; number += 1) {
      if (++scanned % SCAN_CHUNK_LINES === 0) yield undefined;
      const text = titles.get(number) ?? frozen.lines[number - 1]!;
      const span = unitStarts.get(number);
      const labels = landmarks.get(number);
      if (!span && !labels && !heading(number)) {
        continue;
      }
      const headingText = text.replace(HEADING_NOTATION, '').trim();
      const extraLabels = labels?.filter(label => label && label !== headingText && label !== span?.label) ?? [];
      const description = extraLabels.length ? ' — ' + extraLabels.map(label => quote(label, 60)).join(', ') : '';
      const descriptionFull = extraLabels.length ? ' — ' + extraLabels.map(label => quote(label)).join(', ') : '';
      if (span && paged) {
        const marker = UNIT_MARKER.test(text) ? text : '[' + frozen.units!.kind + ' ' + span.unit + ']';
        const title = unitTitle(frozen.lines, number, Math.min(last, span.endLine), heading, frozen.source.format === 'pdf' ? 'pdf' : frozen.units?.kind === 'slide' ? 'slide' : undefined);
        titleLine = title.line;
        const excerpt = frozen.units?.kind === 'slide' && title.text.includes('$') ? formulaCaption : leadingExcerpt;
        const label = title.text ? excerpt(title.text, ENTRY_CHARACTERS)
          : allowImageGuidance ? `read_image(query="… | pages ${span.unit}")` : '[visual-only page]';
        const fullLabel = title.text ? title.text : label;
        yield entry(number, marker + ' ' + label + description, marker + ' ' + fullLabel + descriptionFull,
          [title.text, sourceLabel(span.label), ...extraLabels].filter(Boolean).join(' '));
        continue;
      }
      if (span && UNIT_MARKER.test(text)) {
        const nextTitle = number < last && number < span.endLine && heading(number + 1);
        const nextTitleText = nextTitle ? frozen.lines[number]!.replace(HEADING_NOTATION, '').trim() : '';
        const title = nextTitle ? ` ${leadingExcerpt(nextTitleText, ENTRY_CHARACTERS)}` : '';
        const titleFull = nextTitle ? ` ${nextTitleText}` : '';
        const sourceText = text.replace(/^\[(?:page|slide|section|sheet)[^\]]*\]\s*/iu, '').trim();
        yield entry(number, text + title + description, text + titleFull + descriptionFull,
          [sourceText, nextTitleText, sourceLabel(span.label), ...extraLabels].filter(Boolean).join(' '));
        continue;
      }
      if (span) {
        const titled = heading(number);
        const labelText = span.label && !(titled && span.label.trim() === headingText) ? span.label : '';
        const label = labelText ? ` ${quote(labelText, 60)}` : '';
        const labelFull = labelText ? ` ${quote(labelText)}` : '';
        const showBody = titled || !span.label;
        let shown = showBody ? leadingExcerpt(text, ENTRY_CHARACTERS) : '';
        let shownFull = showBody ? text : '';
        if (!shown && !description && frozen.units?.kind === 'section' && isEbook(frozen.source.format)
          && (frozen.recoveryMode ?? currentRecoveryMode()) === 'heuristic'
          && span.label && PLACEHOLDER_SECTION_LABEL.test(span.label.trim())) {
          const excerpt = unitTitle(frozen.lines, number, Math.min(last, span.endLine), heading);
          if (excerpt.text && excerpt.text !== span.label.trim()) {
            shown = '(excerpt: ' + quote(excerpt.text, ENTRY_CHARACTERS) + ')';
            shownFull = '(excerpt: ' + quote(excerpt.text) + ')';
            if (excerpt.line > number && !landmarks.has(excerpt.line)) titleLine = excerpt.line;
          }
        }
        yield entry(number, `[${frozen.units!.kind} ${span.unit}${label}]${shown ? ` ${shown}` : ''}${description}`,
          `[${frozen.units!.kind} ${span.unit}${labelFull}]${shownFull ? ` ${shownFull}` : ''}${descriptionFull}`,
          [titled ? headingText : '', sourceLabel(span.label), ...extraLabels].filter(Boolean).join(' '));
        continue;
      }
      if (number === titleLine && !labels) continue;
      const previousUnit = unitStarts.get(number - 1);
      if (number === allowedStart || labels || !previousUnit || number > previousUnit.endLine || !UNIT_MARKER.test(frozen.lines[number - 2]!)) {
        yield entry(number, leadingExcerpt(text, ENTRY_CHARACTERS) + description, text + descriptionFull,
          [heading(number) ? headingText : '', ...extraLabels].filter(Boolean).join(' '));
      }
    }
  };
}

export function createOutline(frozen: FrozenReading, options?: { allowImageGuidance?: boolean }) {
  const entries = createOutlineEntries(frozen, options);
  return function* scan(offset: number, last = frozen.totalLines, allowedStart = 1): Generator<ReadingLine | undefined> {
    for (const entry of entries(offset, last, allowedStart)) {
      yield entry === undefined ? undefined : { number: entry.number, text: entry.text };
    }
  };
}
