import { pageNumbers, parseIntervals } from '../view/intervals.js';
import type { DocioTextValue, ReadingFacts } from '../read-window-types.js';

/**
 * Helpers for keying plugin-generated navigation and diagnostic hint lines.
 *
 * Contract: `diagnosticHint`, `noticeKey`, and `deliveredNoticeKeys` MUST ONLY
 * be called on plugin-rendered preamble/hint lines (never on document body
 * lines or raw `N- ` context text). Their patterns are paired with the
 * renderers in `notes.ts` (`omittedLine`), `related.ts` (`renderExplore`),
 * `view-hints.ts` (`sharedPointers`), and `note-policy.ts`
 * (`WORD_EXTERNAL_STORIES`).
 */
export type SeenNotice = (route: string, text: string) => boolean;

export function diagnosticHint(line: string): boolean {
  return /^\(\+\d+ diagnostics?(?: each)?: [^\s)]+(?: \(N=[0-9,-]+\))?\)$/u.test(line);
}

type Converted = NonNullable<ReadingFacts['converted']>;

export function conversionField(format: Converted): string {
  return 'via ' + format.toUpperCase();
}

export function headerDisclosure(compact: boolean): Pick<DocioTextValue, 'documentDisclosure'> {
  return compact ? { documentDisclosure: 'compact' } : {};
}

// Only unnumbered plugin markers confer disclosure. A template that was
// actually delivered covers each named pointer, including later subsets.
const SHARED_POINTER = /^\((Explore|\+\d+ diagnostics? each): ((?:(?:layout|recalculated)\/)?(?:pages|slides|sections|sheets)\/)<N>\/([^\s)]+) \(N=([\d,-]+)\)( \[[^\[\]\n]+\])?\)$/u;

export function deliveredNoticeKeys(route: string | undefined, line: string, limit: number): string[] {
  const key = noticeKey(route, line);
  if (!key) return [];
  const shared = SHARED_POINTER.exec(line);
  if (!shared) {
    const items = /^\(Explore: (.+)\)$/u.exec(line)?.[1]?.split('; ');
    return items && items.length > 1 ? [key, ...items.map(item => '(Explore: ' + item + ')')] : [key];
  }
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
  if (diagnosticHint(line) || /^\(Explore: .+\)$/u.test(line) || SHARED_POINTER.test(line)) return line;
  if (route && /^\(Note: \d+ stor(?:y is|ies are) outside the body reading\b/u.test(line)) {
    return route + '\0' + line;
  }
  return undefined;
}
