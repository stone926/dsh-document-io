import { formulaCaption } from '../office/formula-reading.js';
import { isUnitBannerMarker, type LineMarker } from '../line-marker.js';
import { stripInlineMarkup } from './search-projection.js';
import { isEbook, isWord } from '../document-formats.js';
import type { ReadingLine } from '../read-window-types.js';
import { SCAN_CHUNK_LINES, type FrozenReading } from '../reading-navigation.js';
import { quote } from '../presentation/escape.js';
import { leadingExcerpt } from '../presentation/excerpt.js';
import { currentRecoveryMode } from '../recovery-policy.js';

const HEADING_NOTATION = /^#{1,6}[ \t]+/u;
const PLACEHOLDER_SECTION_LABEL = /^(?:未知|无标题|unknown|untitled|section\s+\d+|chapter\s+\d+|cover|title\s*page)$/iu;
const ENTRY_CHARACTERS = 160;

export function unitTitle(
  lines: readonly string[],
  start: number,
  end: number,
  heading?: (line: number) => boolean,
  style?: 'pdf' | 'word' | 'slide',
  markers?: ReadonlyMap<number, LineMarker>,
) {
  let first = { text: '', line: 0 };
  let fragment = first, fence = '';
  for (let n = start; n <= Math.min(lines.length, end); n++) {
    if (markers?.has(n)) continue;
    const raw = lines[n - 1]!.replace(HEADING_NOTATION, '').trim();
    if (fence) {
      if (raw === fence) fence = '';
      continue;
    }
    const flow = /^(`{3,})mermaid$/u.exec(raw);
    if (flow) { fence = flow[1]!; continue; }
    if (!raw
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

export function createOutline(frozen: FrozenReading, options?: { allowImageGuidance?: boolean }) {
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
  const markers = frozen.lineMarkers;
  const isUnitBanner = (number: number, kind?: string) => isUnitBannerMarker(markers?.get(number), kind);
  const paged = frozen.units?.kind === 'page' || frozen.units?.kind === 'slide';
  const allowImageGuidance = options?.allowImageGuidance !== false;

  let scanned = 0;
  return function* scan(offset: number, last = frozen.totalLines, allowedStart = 1): Generator<ReadingLine | undefined> {
    if (!unitStarts.size && !landmarks.size && !frozen.headingStarts.size && isWord(frozen.source.format)
      && /^(?:(?:binary|review)\/)?reading\.txt$/u.test(frozen.route)) {
      for (let start = 1; start <= last; start += SCAN_CHUNK_LINES) {
        const end = Math.min(last, start + SCAN_CHUNK_LINES - 1);
        const first = unitTitle(frozen.lines, start, end, undefined, 'word', markers);
        if (end < last) yield undefined;
        if (!first.line) continue;
        if (first.line >= offset) yield { number: first.line, text: '[Body] ' + leadingExcerpt(first.text, ENTRY_CHARACTERS) };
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
      const extra = labels?.filter(label => label && label !== headingText && label !== span?.label)
        .map(label => quote(label, 60)).join(', ');
      const description = extra ? ` — ${extra}` : '';
      if (span && paged) {
        const bannerKind = frozen.units!.kind === 'page' ? 'page' as const : 'slide' as const;
        const marker = isUnitBanner(number, bannerKind) ? text : '[' + frozen.units!.kind + ' ' + span.unit + ']';
        const title = unitTitle(frozen.lines, number, Math.min(last, span.endLine), heading, frozen.source.format === 'pdf' ? 'pdf' : frozen.units?.kind === 'slide' ? 'slide' : undefined, markers);
        titleLine = title.line;
        const excerpt = frozen.units?.kind === 'slide' && title.text.includes('$') ? formulaCaption : leadingExcerpt;
        const label = title.text ? excerpt(title.text, ENTRY_CHARACTERS)
          : allowImageGuidance ? `read_image(pages="${span.unit}")` : '[visual-only page]';
        yield { number, text: marker + ' ' + label + description, marker: bannerKind };
        continue;
      }
      if (span && isUnitBanner(number, frozen.units!.kind)) {
        const title = number < last && number < span.endLine && heading(number + 1)
          ? ` ${leadingExcerpt(frozen.lines[number]!.replace(HEADING_NOTATION, '').trim(), ENTRY_CHARACTERS)}` : '';
        yield { number, text: text + title + description, marker: markers!.get(number) };
        continue;
      }
      if (span) {
        const titled = heading(number);
        const label = span.label && !(titled && span.label.trim() === headingText) ? ` ${quote(span.label, 60)}` : '';
        let shown = titled || !span.label ? leadingExcerpt(text, ENTRY_CHARACTERS) : '';
        if (!shown && !description && frozen.units?.kind === 'section' && isEbook(frozen.source.format)
          && (frozen.recoveryMode ?? currentRecoveryMode()) === 'heuristic'
          && span.label && PLACEHOLDER_SECTION_LABEL.test(span.label.trim())) {
          const excerpt = unitTitle(frozen.lines, number, Math.min(last, span.endLine), heading, undefined, markers);
          if (excerpt.text && excerpt.text !== span.label.trim()) {
            shown = '(excerpt: ' + quote(excerpt.text, ENTRY_CHARACTERS) + ')';
            if (excerpt.line > number && !landmarks.has(excerpt.line)) titleLine = excerpt.line;
          }
        }
        yield { number, text: `[${frozen.units!.kind} ${span.unit}${label}]${shown ? ` ${shown}` : ''}${description}` };
        continue;
      }
      if (number === titleLine && !labels) continue;
      const previousUnit = unitStarts.get(number - 1);
      const absorbedByPrevious = Boolean(previousUnit && number <= previousUnit.endLine
        && (isUnitBanner(number - 1, frozen.units?.kind)
          || (paged && unitTitle(frozen.lines, previousUnit.startLine, Math.min(last, previousUnit.endLine), heading,
            frozen.source.format === 'pdf' ? 'pdf' : frozen.units?.kind === 'slide' ? 'slide' : undefined, markers).line === number)));
      if (number === allowedStart || labels || !absorbedByPrevious) {
        yield { number, text: leadingExcerpt(text, ENTRY_CHARACTERS) + description };
      }
    }
  };
}
