import type { SourceChangeNotice } from '../resource-types.js';
import type { DocioNavigationValue, DocioTextValue } from '../read-window-types.js';
import type { ReadingView } from '../view/reading.js';
import type { ViewResult } from '../view/result.js';
import { planOutline } from './outline.js';
import { planSearch } from './search.js';
import { planWindow } from './window.js';
import { planViewWindow, type ViewWindowOptions } from './view-window.js';

export type TextResult = DocioTextValue | DocioNavigationValue | ViewResult;

export async function deliverWindow(view: ReadingView, options: ViewWindowOptions, notice: SourceChangeNotice = {}): Promise<TextResult> {
  if (view.kind === 'sequence') return planViewWindow(view.resources, view.plan, { ...options, notice });
  const { caps, disclosure, signal } = options;
  const budget = {
    offset: view.plan.lines[0]!.start, explicitLimit: options.limit,
    maxLines: caps.readLimit, maxBytes: caps.readMaxBytes, targetBytes: caps.documentReadBytes, signal, disclosure,
  };
  if (view.kind === 'body') return planWindow({ ...view.reading, ...notice },
    { ...budget, summarizeRepetitions: options.summarizeRepetitions });
  const { operation } = view.plan;
  const reading = { ...view.reading, ...notice };
  return operation.kind === 'literal' ? planSearch(reading, { ...budget, pattern: operation.pattern })
    : planOutline(reading, budget);
}
