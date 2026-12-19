import { workbookObjectCoverage } from './office/object-coverage.js';
import type { WorkbookIR } from './grid-types.js';
import type { ResourceState, TextResource } from './resource-types.js';
import { buildProvenancePayload } from './resource-index.js';

export interface ReportSections {
  diagnostics?: unknown;
  nonText?: unknown;
  provenance?: unknown;
  compatibility?: unknown;
  workbook?: unknown;
  embedded?: unknown;
  layout?: unknown;
  coverage?: unknown;
  issues?: unknown;
}

export function resourceReport(state: ResourceState, view: Pick<TextResource, 'alerts' | 'coverage'>, sections: ReportSections = {}) {
  const { provenance = buildProvenancePayload(state), coverage = view.coverage ?? {}, issues = view.alerts, nonText: detail, ...optional } = sections;
  const workbook = sections.workbook as WorkbookIR | undefined;
  const nonText = workbook?.sheets && Array.isArray(workbook.sheets) ? workbookObjectCoverage(workbook, state.workbook?.sheetNames.length) : detail;
  return {
    source: { format: state.format, sha256: state.source.sourceHash },
    ...(provenance !== undefined && { provenance }),
    coverage: nonText && coverage && typeof coverage === 'object' ? { ...coverage, nonText } : coverage,
    issues, ...optional,
  };
}
