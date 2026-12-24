import type { SourceChangeNotice, SourceDto } from '../resource-types.js';
import type { ExploreResource, ReadingContext, ReadingFacts, ReadingNote, ReadingOmissions, ReadingPart, RelatedResource } from '../read-window-types.js';
import type { ViewLine } from './project.js';
import type { ReadWindow } from './plan.js';
import type { Find, Operation } from './find.js';

interface GroupSource {
  file_path: string;
  totalLines: number;
  part?: ReadingPart;
  context?: ReadingContext;
  outside?: true;
  showExtent?: true;
  hints: string[];
  facts?: ReadingFacts;
  explore?: ExploreResource[];
  related?: RelatedResource[];
  omitted?: ReadingOmissions;
}

export interface ViewGroup extends GroupSource {
  lines: ViewLine[];
}

export interface ViewResult extends SourceChangeNotice {
  kind: 'docio-view';
  path: string;
  root?: string;
  source?: SourceDto;
  documentDisclosure?: 'compact';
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
