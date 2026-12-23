import type {
  AlertImpact, AlertParams, AlertUnit, ResourceAlert, ResourceReference, SourceChangeNotice, SourceDto, TextUnits, UnitKind,
} from './resource-types.js';
import type { CellLocation } from './view/cell-matches.js';
import type { LineExtent } from './reading-facts.js';
import type { LineMarker } from './line-marker.js';
import type { CellResolver, StructuredCell } from './structured-cells.js';
import type { ReadWindow, ResourceNext } from './view/plan.js';

export interface ReadingLine {
  number: number;
  text: string;
  marker?: LineMarker;
}

export interface ReadingRepetition extends LineExtent {
  originalLine: number;
}

export interface ReadingPart {
  kind: UnitKind;
  index: number;
  total?: number;
  label?: string;
  range?: string;
  visibility?: 'hidden' | 'veryHidden';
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
  hiddenSummary?: string;
}

export interface ReadingContext {
  lines: ReadingLine[];
  merges?: string[];
}

export interface ReadingNote {
  code: string;
  severity: string;
  scope: 'document' | 'unit';
  message?: string;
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
  coveredBy?: { start: number; end: number }[];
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
  resolveCells?: CellResolver;
}

export interface WindowCandidate extends ReadingAddress {
  speakerNotes?: LineExtent[];
  sourceHash?: string;
  offset: number;
  lines: ReadingLine[];
  units?: ReadingUnits;
  context?: ReadingContext;
  references: ResourceReference[];
  alerts: ResourceAlert[];
  diagnosticsRoute?: string;
}

export interface DocioTextValue extends Omit<ReadingAddress, 'resolveCells'> {
  kind: 'docio-text';
  path: string;
  mode: 'text';
  repetitions?: ReadingRepetition[];
  offset: number;
  lines: (ReadingLine & { role: 'body'; unit?: NavigationUnit; cells?: StructuredCell[] })[];
  units?: ReadingUnits;
  context?: ReadingContext;
  window: ReadWindow<ResourceNext>;
  notes: ReadingNote[];
  related: RelatedResource[];
  omitted: ReadingOmissions;
}

export type ReadingNavigation =
  { kind: 'docio-search'; mode: 'literal'; find: string } | { kind: 'docio-outline'; mode: 'outline' };

export interface NavigationUnit extends AlertUnit {
  label?: string;
}

interface NavigationResult extends Omit<ReadingAddress, 'resolveCells'> {
  path: string;
  scanned: { from: number; to: number };
  lines: (ReadingLine & CellLocation & { role: 'hit' | 'outline'; unit?: NavigationUnit; cells?: StructuredCell[] })[];
  notes: ReadingNote[];
  omitted: ReadingOmissions;
  window: ReadWindow<ResourceNext>;
}

export type DocioNavigationValue = ReadingNavigation & NavigationResult;
