import type {
  AlertImpact, AlertParams, AlertUnit, ResourceAlert, ResourceReference, SourceChangeNotice, SourceDto, TextUnits, UnitKind,
} from './resource-types.js';

export interface ReadingLine {
  number: number;
  text: string;
}

export interface ReadingPart {
  kind: UnitKind;
  index: number;
  total?: number;
  label?: string;
  range?: string;
}

export interface ReadingFacts {
  quality: 'known-loss' | 'not-verified';
  converted?: 'docx' | 'pptx' | 'xlsx';
  visualOnlyObjectCount?: number;
  uniqueVisualObjectCount?: number;
  drawingsNotExtracted?: number;
  pagesWithoutText?: number;
  recalculated?: true;
  unitTotal?: number;
}

export interface ReadingContext {
  lines: ReadingLine[];
  merges?: string[];
}

export interface ReadingNote {
  code: string;
  severity: string;
  scope: 'document' | 'unit';
  unit?: AlertUnit;
  units?: { kind: UnitKind; indices: number[] };
  impact?: AlertImpact;
  count?: number;
  params?: AlertParams;
}

export interface RelatedResource {
  label: string;
  kind: string;
  uri: string;
}

export interface ExploreResource {
  route: string;
  summary: string;
  uri: string;
}

export interface ReadingOmissions {
  notes: number;
  related: number;
  diagnostics: number;
  diagnosticsRoute?: string;
}

export interface ReadingUnits extends TextUnits {
  exact: boolean;
}

interface ReadingAddress extends SourceChangeNotice {
  resourceUri: string;
  root: string;
  route: string;
  source: SourceDto;
  part?: ReadingPart;
  facts: ReadingFacts;
  totalLines: number;
  explore?: ExploreResource[];
  documentDisclosure?: 'compact';
}

export interface WindowCandidate extends ReadingAddress {
  sourceHash?: string;
  offset: number;
  lines: ReadingLine[];
  units?: ReadingUnits;
  context?: ReadingContext;
  references: ResourceReference[];
  alerts: ResourceAlert[];
  diagnosticsRoute?: string;
}

export interface DocioTextValue extends ReadingAddress {
  kind: 'docio-text';
  schemaVersion: 5;
  offset: number;
  lines: ReadingLine[];
  units?: ReadingUnits;
  context?: ReadingContext;
  window: {
    stop: 'end' | 'window' | 'limit' | 'cap';
    next: { file_path: string; offset: number } | null;
  };
  notes: ReadingNote[];
  related: RelatedResource[];
  omitted: ReadingOmissions;
}

export type ReadingNavigation =
  { kind: 'docio-search'; pattern: string } | { kind: 'docio-outline' };

export interface NavigationUnit extends AlertUnit {
  label?: string;
}

interface NavigationResult extends ReadingAddress {
  schemaVersion: 5;
  scanned: { from: number; to: number };
  lines: (ReadingLine & { unit?: NavigationUnit })[];
  notes: ReadingNote[];
  omitted: ReadingOmissions;
  more: { offset: number } | null;
}

export type DocioNavigationValue = ReadingNavigation & NavigationResult;
