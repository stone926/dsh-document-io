import type { DocioNavigationValue, WindowCandidate } from './read-window-types.js';
import type { ReadingLandmark, ResourceState, RubyLineSpan, TextResource } from './resource-types.js';
import type { RecoveryMode } from './recovery-policy.js';
import type { LineMarker } from './line-marker.js';
import type { LineBlock } from './grid-types.js';

export type FrozenReadingSummary = Omit<WindowCandidate, 'offset' | 'lines' | 'context' | 'references' | 'speakerNotes'>;

export const SCAN_CHUNK_LINES = 128;

export interface SearchContext {
  blocks?: readonly LineBlock[];
  unreadSheets?: readonly string[];
  scannedSheets?: readonly string[];
  sheetVisibility?: 'hidden' | 'veryHidden';
  totalSheets?: number;
  rubyLines?: Readonly<Record<number, readonly RubyLineSpan[]>>;
  softHyphens?: Readonly<Record<number, readonly number[]>>;
}

export interface FrozenReading extends FrozenReadingSummary {
  contextAt?: (offset: number) => WindowCandidate['context'];
  recoveryMode?: RecoveryMode;
  references?: WindowCandidate['references'];
  lines: readonly string[];
  headingStarts: ReadonlySet<number>;
  lineMarkers?: ReadonlyMap<number, LineMarker>;
  outlineLandmarks?: readonly ReadingLandmark[];
  searchContext?: SearchContext;
}

export type ReadingProjection<Value extends FrozenReading | WindowCandidate> =
  (state: ResourceState, route: string, resource: TextResource) => Value;

export type NavigationLine = DocioNavigationValue['lines'][number];

const HEADING_LABELS = new Set(['title', 'section_header']);
export function isReadingHeading(block: LineBlock): boolean {
  return !!block.heading || !!block.label && HEADING_LABELS.has(block.label);
}

export function headingStarts(resource: TextResource): ReadonlySet<number> {
  const lines = new Set<number>();
  for (const block of resource.blocks ?? []) {
    if (isReadingHeading(block) && block.startLine >= 1
      && block.startLine <= resource.lines.length) {
      lines.add(block.startLine);
    }
  }
  return lines;
}
