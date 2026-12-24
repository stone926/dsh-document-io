import type { ToolExecutionToken } from '@deepseek-ai/dsh-tools';
import type { SourceChangeNotice } from '../resource-types.js';
import { parseResourceUri } from '../resource-uri.js';
import type { BoundView } from '../view/reading.js';
import type { TextResult } from '../presentation/reading.js';
import type { DocumentDisclosureFlags } from '../presentation/window.js';
import type { PendingDelivery, SessionDisclosureTracker } from './session-disclosure.js';
import { isDocumentReading } from '../presentation/header.js';
import { disclosureRecord } from '../presentation/disclosure.js';

export function disclosureFor(binding: BoundView, notice: SourceChangeNotice, tracker: SessionDisclosureTracker | undefined,
  agent: unknown, dpi: number, options?: { fullMetadata?: boolean; token?: ToolExecutionToken }): DocumentDisclosureFlags {
  const { source, view } = binding;
  const reading = view.kind === 'sequence' ? undefined : view.reading;
  let route = reading?.route ?? 'reading.txt';
  let document = reading ? isDocumentReading(reading) : false;
  if (view.kind === 'sequence' && view.plan.selector.kind === 'resource') {
    try {
      const parsed = parseResourceUri(view.resources.replayPath);
      route = parsed.route;
      document = isDocumentReading({ source, route: parsed.route });
    } catch {
      document = false;
    }
  }
  if (!tracker || !agent || options?.fullMetadata) {
    return { header: document, explore: document, notes: document, formulaLegend: true, tableLegend: true };
  }
  return tracker.planDisclosure(agent, source.mount, source.version, route, {
    isDocumentReading: document,
    recalculated: !!(reading?.facts.recalculated ?? view.plan.recalculate),
    hasFormulaLegend: reading?.alerts.some(alert => alert.code === 'WORKBOOK_FORMULA_LEGEND') ?? true,
    forceHeader: !!notice.sourceChanged, targetDpi: dpi,
    displayPath: source.displayPath,
    ...(options?.token ? { token: options.token } : {}),
  });
}

export function pendingReading(value: TextResult, agent: unknown, onDelivered?: () => void): PendingDelivery {
  if (!value.source) throw new TypeError('Missing document source.');
  return {
    agent,
    record: disclosureRecord(value),
    ...(onDelivered ? { onDelivered } : {}),
  };
}
