import type { SourceChangeNotice, SourceDto } from '../resource-types.js';
import type { ViewLine } from './project.js';
import type { TextQuery } from './plan.js';
import type { Find, Operation } from './find.js';

export interface ViewGroup {
  file_path: string;
  totalLines: number;
  lines: ViewLine[];
  label?: string;
  outside?: true;
  notes: string[];
}

export interface ViewResult extends SourceChangeNotice {
  kind: 'docio-view';
  schemaVersion: 6;
  path: string;
  source?: SourceDto;
  mode: Operation['kind'];
  find?: Find;
  groups: ViewGroup[];
  window: {
    stop: 'end' | 'limit' | 'window' | 'cap';
    next: TextQuery | null;
  };
}
