import type { ResourceState, TextResource } from './resource-types.js';
import { buildProvenancePayload } from './resource-index.js';

export interface ReportSections {
  diagnostics?: unknown;
  provenance?: unknown;
  compatibility?: unknown;
  workbook?: unknown;
  embedded?: unknown;
  layout?: unknown;
  coverage?: unknown;
  issues?: unknown;
}

export function resourceReport(state: ResourceState, view: Pick<TextResource, 'alerts' | 'coverage'>, sections: ReportSections = {}) {
  const { provenance = buildProvenancePayload(state), coverage = view.coverage ?? {}, issues = view.alerts, ...optional } = sections;
  return {
    schema: 'docio-report-v1',
    source: { format: state.format, sha256: state.source.sourceHash },
    ...(provenance !== undefined && { provenance }),
    coverage, issues, ...optional,
  };
}
