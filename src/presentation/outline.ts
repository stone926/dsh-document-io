import type { DocioNavigationValue } from '../read-window-types.js';
import type { FrozenReading } from '../reading-navigation.js';
import { quote } from './escape.js';
import { leadingExcerpt } from './excerpt.js';
import { planNavigation, SCAN_CHUNK_LINES, type NavigationOptions, type NavigationScan } from './navigation.js';

const HEADING_NOTATION = /^#{1,6}[ \t]+/u;
const UNIT_MARKER = /^\[(?:page|slide|section|sheet)(?=\s|\]|:)/iu;
const ENTRY_CHARACTERS = 160;

function* entries(frozen: FrozenReading, offset: number): NavigationScan {
  const unitStarts = new Map(frozen.units?.spans.map(span => [span.startLine, span]));
  const landmarks = new Map<number, string[]>();
  for (const { line, label } of frozen.outlineLandmarks ?? []) {
    const labels = landmarks.get(line) ?? [];
    labels.push(label);
    landmarks.set(line, labels);
  }
  const nativePages = frozen.source.format === 'pdf';
  const heading = (number: number) => !nativePages && frozen.headingStarts.has(number);

  for (let number = offset; number <= frozen.totalLines; number += 1) {
    if (number > offset && (number - offset) % SCAN_CHUNK_LINES === 0) yield undefined;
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
    if (span && UNIT_MARKER.test(text)) {
      const title = number < span.endLine && heading(number + 1)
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
    const previousUnit = unitStarts.get(number - 1);
    if (labels || !previousUnit || number > previousUnit.endLine || !UNIT_MARKER.test(frozen.lines[number - 2]!)) {
      yield { number, text: leadingExcerpt(text, ENTRY_CHARACTERS) + description };
    }
  }
}

export function planOutline(frozen: FrozenReading, options: NavigationOptions): Promise<DocioNavigationValue> {
  return planNavigation(frozen, { kind: 'docio-outline', hits: entries(frozen, options.offset) }, options);
}
