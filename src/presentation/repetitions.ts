import { isPresentation } from '../document-formats.js';
import { PDF_VISUAL_ONLY_MARKER } from '../pdf/pdf-native-visual-coverage.js';
import { numberedLineBytes } from '../reading-facts.js';
import type { DocioTextValue, ReadingRepetition, WindowCandidate } from '../read-window-types.js';

// A reference is local to one response. Keep all underlying lines, including
// the first occurrence, directly addressable by their original numbers.
function speakerRepetitions(value: DocioTextValue, candidate: WindowCandidate): ReadingRepetition[] {
  const originals = new Map<string, { line: number; slide: number }>();
  const repeats: ReadingRepetition[] = [];
  const spans = value.units!.spans;
  let cursor = 0;
  const last = value.offset + value.lines.length - 1;
  for (const { startLine, endLine } of candidate.speakerNotes ?? []) {
    if (startLine < value.offset || endLine > last) continue;
    while (cursor < spans.length && spans[cursor]!.endLine < startLine) cursor++;
    const slide = spans[cursor];
    if (!slide || slide.startLine > startLine || slide.endLine < endLine) continue;
    const key = value.lines.slice(startLine - value.offset, endLine - value.offset + 1).map(line => line.text).join('\n');
    const original = originals.get(key);
    if (!original) originals.set(key, { line: startLine, slide: slide.unit });
    else if (original.slide !== slide.unit) repeats.push({ startLine, endLine, originalLine: original.line });
  }
  return repeats;
}

function markerPair(value: DocioTextValue, start: number, page: number): boolean {
  const index = start - value.offset;
  const first = value.lines[index];
  const second = value.lines[index + 1];
  return first?.marker === 'page' && first.text === '[page ' + page + ']'
    && second?.marker === 'visual-only-page' && second.text === PDF_VISUAL_ONLY_MARKER;
}

function scanRepetitions(value: DocioTextValue, candidate: WindowCandidate): ReadingRepetition[] {
  const scans = new Set(candidate.alerts.flatMap(alert => alert.code === 'PDF_NO_NATIVE_TEXT'
    && alert.unit?.kind === 'page' ? [alert.unit.index] : []));
  const repeats: ReadingRepetition[] = [];
  let previous: number | undefined, originalLine = 0;
  for (const { startLine, endLine, unit } of value.units!.spans) {
    if (endLine !== startLine + 1 || !scans.has(unit) || !markerPair(value, startLine, unit)) {
      previous = undefined;
      continue;
    }
    if (previous !== unit - 1) originalLine = startLine;
    else if (startLine === originalLine + 2) repeats.push({ startLine, endLine, originalLine });
    else repeats.at(-1)!.endLine = endLine;
    previous = unit;
  }
  return repeats;
}

function lineRange(first: number, last: number): string {
  return first === last ? String(first) : first + '-' + last;
}

export function repetitionHeading(value: DocioTextValue, repeat: ReadingRepetition): string {
  const { startLine, endLine, originalLine } = repeat;
  if (value.units?.kind === 'page') {
    const page = value.units.spans.find(span => span.startLine === startLine)!.unit;
    return '(Lines ' + startLine + '-' + endLine + ' repeat the marker pair for pages '
      + lineRange(page, page + (endLine - startLine - 1) / 2) + ')';
  }
  const original = lineRange(originalLine, originalLine + endLine - startLine);
  return '(Speaker notes L' + lineRange(startLine, endLine) + ' match L' + original + ')';
}

export function planRepetitions(value: DocioTextValue, candidate: WindowCandidate): ReadingRepetition[] {
  if (value.part || value.route !== 'reading.txt' || !value.units) return [];
  const repeats = value.units.kind === 'slide' && isPresentation(value.source.format)
    ? speakerRepetitions(value, candidate)
    : value.units.kind === 'page' && value.units.exact && value.source.format === 'pdf'
      ? scanRepetitions(value, candidate) : [];
  return repeats.filter(repeat => {
    const bytes = value.lines.slice(repeat.startLine - value.offset, repeat.endLine - value.offset + 1)
      .reduce((sum, line) => sum + numberedLineBytes(line), 0);
    return bytes > Buffer.byteLength(repetitionHeading(value, repeat)) + 1;
  });
}

// Renderers can receive serialized tool results. Validate both the target and
// the reference so stale metadata can never silently hide a changed line.
export function validRepetitions(value: DocioTextValue): boolean {
  const { repetitions, offset, lines, units } = value;
  if (!repetitions?.length) return true;
  if (!units || value.part || value.route !== 'reading.txt') return false;
  const pages = units.kind === 'page' && value.source.format === 'pdf' && units.exact;
  if (!pages && !(units.kind === 'slide' && isPresentation(value.source.format))) return false;
  const spans = new Map(units.spans.map(span => [span.startLine, span]));
  const hidden = new Set<number>();
  let last = offset - 1;
  for (const { startLine, endLine, originalLine } of repetitions) {
    if (![startLine, endLine, originalLine].every(Number.isSafeInteger) || startLine <= last || endLine < startLine
      || endLine >= offset + lines.length || originalLine < offset || originalLine >= startLine) return false;
    if (pages) {
      const initial = spans.get(originalLine);
      if (!initial || originalLine <= last || originalLine + 2 !== startLine || (endLine - startLine) % 2 !== 1) return false;
      for (let i = originalLine; i <= endLine; i += 2) {
        const span = spans.get(i);
        if (!span || span.endLine !== i + 1 || span.unit !== initial.unit + (i - originalLine) / 2
          || !markerPair(value, i, span.unit)) return false;
      }
    } else {
      if (originalLine + endLine - startLine >= startLine) return false;
      for (let i = startLine; i <= endLine; i++) {
        const from = originalLine + i - startLine;
        if (hidden.has(from) || lines[i - offset]!.text !== lines[from - offset]!.text) return false;
        hidden.add(i);
      }
    }
    last = endLine;
  }
  return true;
}
