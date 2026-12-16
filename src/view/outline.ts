import type { ReadingLine } from '../read-window-types.js';
import { SCAN_CHUNK_LINES, type FrozenReading } from '../reading-navigation.js';
import { quote } from '../presentation/escape.js';
import { leadingExcerpt } from '../presentation/excerpt.js';

const HEADING_NOTATION = /^#{1,6}[ \t]+/u;
const UNIT_MARKER = /^\[(?:page|slide|section|sheet)(?=\s|\]|:)/iu;
const ENTRY_CHARACTERS = 160;

export function unitTitle(lines: readonly string[], start: number, end: number, heading: (line: number) => boolean = () => false) {
  let first = { text: '', line: 0 };
  for (let n = start; n <= Math.min(lines.length, end); n++) {
    const text = lines[n - 1]!.replace(HEADING_NOTATION, '').trim();
    if (!text || UNIT_MARKER.test(text) || /^\[(?:figure|image|table|notes|embedded|graphics|no native text)\b/iu.test(text)) continue;
    if (heading(n)) return { text, line: n };
    if (!first.line) first = { text, line: n };
  }
  return first;
}

export function createOutline(frozen: FrozenReading) {
  const unitStarts = new Map(frozen.units?.spans.map(span => [span.startLine, span]));
  const landmarks = new Map<number, string[]>();
  for (const { line, label } of frozen.outlineLandmarks ?? []) {
    const labels = landmarks.get(line) ?? [];
    labels.push(label);
    landmarks.set(line, labels);
  }
  const heading = (number: number) => frozen.headingStarts.has(number);
  const paged = frozen.units?.kind === 'page' || frozen.units?.kind === 'slide';

  let scanned = 0;
  return function* scan(offset: number, last = frozen.totalLines, allowedStart = 1): Generator<ReadingLine | undefined> {
    let titleLine = 0;
    for (let number = offset; number <= last; number += 1) {
      if (++scanned % SCAN_CHUNK_LINES === 0) yield undefined;
      const text = frozen.lines[number - 1]!;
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
        const marker = UNIT_MARKER.test(text) ? text : '[' + frozen.units!.kind + ' ' + span.unit + ']';
        const title = unitTitle(frozen.lines, number, Math.min(last, span.endLine), heading);
        titleLine = title.line;
        yield { number, text: marker + (title.text ? ' ' + leadingExcerpt(title.text, ENTRY_CHARACTERS) : '') + description };
        continue;
      }
      if (span && UNIT_MARKER.test(text)) {
        const title = number < last && number < span.endLine && heading(number + 1)
          ? ` ${leadingExcerpt(frozen.lines[number]!.replace(HEADING_NOTATION, '').trim(), ENTRY_CHARACTERS)}` : '';
        yield { number, text: text + title + description };
        continue;
      }
      if (span) {
        const titled = heading(number);
        const label = span.label && !(titled && span.label.trim() === headingText) ? ` ${quote(span.label, 60)}` : '';
        const shown = titled || !span.label ? leadingExcerpt(text, ENTRY_CHARACTERS) : '';
        yield { number, text: `[${frozen.units!.kind} ${span.unit}${label}]${shown ? ` ${shown}` : ''}${description}` };
        continue;
      }
      if (number === titleLine && !labels) continue;
      const previousUnit = unitStarts.get(number - 1);
      if (number === allowedStart || labels || !previousUnit || number > previousUnit.endLine || !UNIT_MARKER.test(frozen.lines[number - 2]!)) {
        yield { number, text: leadingExcerpt(text, ENTRY_CHARACTERS) + description };
      }
    }
  };
}
