import { effectiveDocumentReadBytes } from '../config.js';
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
  const cells = view.plan.cells;
  const budget = {
    offset: view.plan.lines[0]!.start, explicitLimit: options.limit,
    maxLines: caps.readLimit, maxBytes: caps.readMaxBytes, targetBytes: effectiveDocumentReadBytes(caps),
    ...(cells ? { cells: true } : {}),
    signal, disclosure,
  };
  if (view.kind === 'body') {
    const planned = planWindow({ ...view.reading, ...notice },
      { ...budget, summarizeRepetitions: options.summarizeRepetitions });
    if (!cells || !view.reading.resolveCells || !planned.lines.length) return planned;
    const byLine = await view.reading.resolveCells(planned.lines, signal);
    if (!byLine.size) return planned;
    return {
      ...planned,
      lines: planned.lines.map(row => {
        const rowCells = byLine.get(row.number);
        return rowCells ? { ...row, cells: rowCells } : row;
      }),
    };
  }
  const { operation } = view.plan;
  const reading = { ...view.reading, ...notice };
  return operation.kind === 'literal'
    ? planSearch(reading, { ...budget, pattern: operation.pattern, maxLineLength: caps.readMaxLineLength })
    : planOutline(reading, budget);
}
