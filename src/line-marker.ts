import type { LineBlock } from './grid-types.js';

export const PDF_VISUAL_ONLY_MARKER = '[visual-only page]';

export const LINE_MARKERS = ['page', 'visual-only-page', 'slide', 'sheet', 'layout-intro'] as const;
export type LineMarker = (typeof LINE_MARKERS)[number];

const MARKER_SET: ReadonlySet<string> = new Set(LINE_MARKERS);

export function isLineMarker(value: unknown): value is LineMarker {
  return typeof value === 'string' && MARKER_SET.has(value);
}

/**
 * Check whether a generated marker represents a unit banner (page, slide, or sheet).
 * When `kind` is provided, requires the marker to match that unit kind.
 */
export function isUnitBannerMarker(marker: LineMarker | undefined, kind?: string): boolean {
  if (!marker) return false;
  if (kind) return marker === kind;
  return marker === 'page' || marker === 'slide' || marker === 'sheet';
}

/**
 * Contract check: a line carrying a generated `marker` must match the canonical
 * form produced for that marker kind. Source lines never carry `marker`.
 */
export function validLineMarker(
  marker: LineMarker | undefined,
  text: string,
  unit?: { kind: string; index: number },
  role?: 'body' | 'outline' | 'hit' | 'context',
): boolean {
  if (marker === undefined) return true;
  if (!isLineMarker(marker)) return false;
  if (role === 'outline') {
    switch (marker) {
      case 'page':
        return unit?.kind === 'page'
          ? new RegExp(`^\\[page ${unit.index}(?:, native text in extractor order)?\\](?: |$)`, 'u').test(text)
          : /^\[page [1-9]\d*(?:, native text in extractor order)?\](?: |$)/u.test(text);
      case 'slide':
        return unit?.kind === 'slide'
          ? new RegExp(`^\\[[Ss]lide ${unit.index}(?: \\(hidden\\))?\\](?: |$)`, 'u').test(text)
          : /^\[[Ss]lide [1-9]\d*(?: \(hidden\))?\](?: |$)/u.test(text);
      case 'sheet':
        return unit?.kind === 'sheet'
          ? text.startsWith(`[Sheet ${unit.index}/`)
          : /^\[Sheet [1-9]\d*\/[1-9]\d* /u.test(text);
      default:
        return false;
    }
  }
  switch (marker) {
    case 'page':
      if (unit?.kind === 'page') {
        return text === `[page ${unit.index}]`
          || text === `[page ${unit.index}, native text in extractor order]`;
      }
      return /^\[page [1-9]\d*(?:, native text in extractor order)?\]$/u.test(text);
    case 'visual-only-page':
      return text === PDF_VISUAL_ONLY_MARKER;
    case 'slide':
      if (unit?.kind === 'slide') {
        return text === `[Slide ${unit.index}]` || text === `[Slide ${unit.index} (hidden)]`;
      }
      return /^\[Slide [1-9]\d*(?: \(hidden\))?\]$/u.test(text);
    case 'sheet':
      if (unit?.kind === 'sheet') {
        return text.startsWith(`[Sheet ${unit.index}/`);
      }
      return /^\[Sheet [1-9]\d*\/[1-9]\d* /u.test(text);
    case 'layout-intro':
      if (unit?.kind === 'page') {
        return text.startsWith(`Derived Office layout page ${unit.index}; `)
          && text.endsWith('; source-object mapping unknown');
      }
      return /^Derived Office layout page [1-9]\d*; .+?; source-object mapping unknown$/u.test(text);
  }
}

/**
 * Extract the 1-based line-number -> marker map from structural LineBlocks.
 * Only generated blocks with a marker contribute, anchored at `block.startLine`.
 */
export function blockLineMarkers(blocks: readonly LineBlock[] | undefined): Map<number, LineMarker> {
  const markers = new Map<number, LineMarker>();
  for (const block of blocks ?? []) {
    if (block.generated && block.marker) {
      markers.set(block.startLine, block.marker);
    }
  }
  return markers;
}
