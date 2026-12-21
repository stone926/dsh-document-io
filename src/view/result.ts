import type { SourceChangeNotice, SourceDto } from '../resource-types.js';
import type { ExploreResource, ReadingFacts, ReadingNote, ReadingOmissions, ReadingPart, RelatedResource } from '../read-window-types.js';
import type { ViewLine } from './project.js';
import type { ReadWindow } from './plan.js';
import type { Find, Operation } from './find.js';

interface GroupSource {
  file_path: string;
  totalLines: number;
  part?: ReadingPart;
  outside?: true;
  showExtent?: true;
  hints: string[];
  facts?: ReadingFacts;
  explore?: ExploreResource[];
  related?: RelatedResource[];
  omitted?: ReadingOmissions;
  /** Presentation/search projection for this group when it differs from the top-level defaults. */
  mode?: Operation['kind'];
  /** Search conditions for this group when they differ from the top-level defaults. */
  find?: Find;
  /** The group's search matched outline entries instead of body lines. */
  outline?: true;
  /** Source evidence for this group when the view combines multiple sources. */
  source?: SourceDto;
  /** Canonical stages of the branch that produced this group (path omitted). */
  query?: string;
  /** A branch-level failure; failed groups carry no lines and cover no lines. */
  error?: { code: string; message: string };
}

export interface ViewGroup extends GroupSource {
  lines: ViewLine[];
}

export interface ViewResult extends SourceChangeNotice {
  kind: 'docio-view';
  path: string;
  /** Root document header/Explore/notes were already disclosed in this session. */
  documentDisclosure?: 'compact';
  /** Canonical query spelling when the view was produced by a composed query. */
  query?: string;
  source?: SourceDto;
  mode: Operation['kind'];
  find?: Find;
  hints?: string[];
  notes: (ReadingNote & { group: number })[];
  groups: GroupSource[];
  lines: (ViewLine & { group: number })[];
  totalLines: number;
  window: ReadWindow;
}

// The public value owns each row once. Local numbers and empty groups survive flattening.
export function flattenGroups(groups: ViewGroup[]) {
  const lines: ViewResult['lines'] = [];
  let totalLines = 0;
  const sources = groups.map(({ lines: rows, ...source }, group) => {
    totalLines += source.totalLines;
    for (const row of rows) lines.push({ ...row, group });
    return source;
  });
  return { groups: sources, totalLines, lines };
}

export function groupLines({ groups, lines }: Pick<ViewResult, 'groups' | 'lines'>): ViewGroup[] {
  const blocks: ViewGroup[] = groups.map(group => ({ ...group, lines: [] }));
  for (const line of lines) blocks[line.group]!.lines.push(line);
  return blocks;
}
