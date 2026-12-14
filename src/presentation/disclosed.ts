import { pageNumbers, parseIntervals } from '../view/intervals.js';
import type { DocioTextValue, ReadingFacts } from '../read-window-types.js';

export type SeenNotice = (route: string, text: string) => boolean;

export function diagnosticHint(line: string): boolean {
  return /^\(\+\d+ diagnostics?(?: each)?: [^\s)]+(?: \(N=[0-9,-]+\))?\)$/u.test(line);
}

type Converted = NonNullable<ReadingFacts['converted']>;

export function conversionField(format: Converted): string {
  return 'read through a converted ' + format.toUpperCase() + ' copy';
}

export function conversionNotice(format: Converted): string {
  const field = conversionField(format);
  return '(' + field[0]!.toUpperCase() + field.slice(1) + ')';
}

export function headerDisclosure(reading: Pick<DocioTextValue, 'facts' | 'route'>, compact: boolean, seen?: SeenNotice)
  : Pick<DocioTextValue, 'documentDisclosure'> {
  if (compact) return { documentDisclosure: 'compact' };
  const format = reading.facts.converted;
  return format && seen?.(reading.route, conversionNotice(format)) ? { documentDisclosure: 'conversion-seen' } : {};
}

const conversions = (['docx', 'pptx', 'xlsx'] as const).map(format => ({
  notice: conversionNotice(format),
  field: conversionField(format),
}));

// Only unnumbered plugin markers confer disclosure. A template that was
// actually delivered covers each named pointer, including later subsets.
const SHARED_POINTER = /^\((Explore|\+\d+ diagnostics? each): ((?:(?:layout|recalculated)\/)?(?:pages|slides|sections|sheets)\/)<N>\/([^\s)]+) \(N=([\d,-]+)\)( \[[^\[\]\n]+\])?\)$/u;
const UNIT_EXPLORE = /^\(Explore: (?:(?:layout|recalculated)\/)?(?:pages|slides|sections|sheets)\/[1-9]\d*\/[^\s)]+(?: \[[^\[\]\n]+\])?\)$/u;

export function deliveredNoticeKeys(route: string | undefined, line: string, limit: number): string[] {
  const key = noticeKey(route, line);
  if (!key) return [];
  const shared = SHARED_POINTER.exec(line);
  if (!shared) return [key];
  try {
    const [, label, prefix, suffix, indices, summary = ''] = shared;
    const numbers = pageNumbers(parseIntervals(indices, 'pages'), limit);
    const start = '(' + label!.replace(' each', '') + ': ' + prefix;
    return [key, ...numbers.map(n => start + n + '/' + suffix + summary + ')')];
  } catch {
    // Large or incomplete selections can only match the full marker.
    return [key];
  }
}

// Only reusable navigation hints have a history. The exact text distinguishes
// changed counts and pointers. Conversion applies to all leaves of this copy.
export function noticeKey(route: string | undefined, line: string): string | undefined {
  // A diagnostic line already names the exact target relative to the version root.
  if (diagnosticHint(line) || UNIT_EXPLORE.test(line) || SHARED_POINTER.test(line)) return line;
  const header = /^\((?:doc document|ppt document|xls workbook), ([^,;]+)[,;]/u.exec(line);
  for (const { notice, field } of conversions) {
    if (line === notice || header?.[1] === field) return notice;
  }
  if (route && /^\(Note: \d+ stor(?:y is|ies are) outside the body reading\b/u.test(line)) {
    return route + '\0' + line;
  }
  return undefined;
}
