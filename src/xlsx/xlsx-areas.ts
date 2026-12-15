import { columnName } from '../grid.js';
import type { Rectangle, Selection } from '../grid-types.js';
import { closedRange, invalidSelection, selectionCell } from '../selection.js';
import { sheetReference, type WorksheetProbe, type WorksheetReference } from '../view/worksheet-reference.js';

interface Sheet { name: string; type: string; state: string }
type Axis = NonNullable<WorksheetReference['axis']>;
type Measure = (include: (area: Rectangle) => void) => Promise<void>;

// Collect only the bounds that actually intersect each strip. A style-only
// record or an unrelated faraway cell must not inflate the rendered rectangle.
function strip(axis: Axis) {
  const rows = axis.kind === 'rows';
  const ordinal = (s: string) => rows ? Number(s) : selectionCell(s + '1').column;
  const first = ordinal(axis.start), last = ordinal(axis.end);
  let low = Infinity, high = 0;
  return {
    include(area: Rectangle) {
      if (rows ? area.lastRow < first || area.firstRow > last : area.lastCol < first || area.firstCol > last) return;
      low = Math.min(low, rows ? area.firstCol : area.firstRow);
      high = Math.max(high, rows ? area.lastCol : area.lastRow);
    },
    range(extent: Rectangle) {
      // An empty strip still has a stable address and produces an empty-range reading.
      const start = high ? Math.max(first, rows ? extent.firstRow : extent.firstCol) : first;
      const end = high ? Math.min(last, rows ? extent.lastRow : extent.lastCol) : first;
      const a = high ? low : 1, b = high || 1;
      return rows ? columnName(a) + start + ':' + columnName(b) + end
        : columnName(start) + a + ':' + columnName(end) + b;
    },
  };
}

async function measureAxes(entries: { index: number; axis: Axis }[], measure: Measure, result: Selection[]) {
  const strips = entries.map(({ axis }) => strip(axis));
  const extent = { firstRow: Infinity, lastRow: 0, firstCol: Infinity, lastCol: 0 };
  await measure(area => {
    extent.firstRow = Math.min(extent.firstRow, area.firstRow);
    extent.firstCol = Math.min(extent.firstCol, area.firstCol);
    extent.lastRow = Math.max(extent.lastRow, area.lastRow);
    extent.lastCol = Math.max(extent.lastCol, area.lastCol);
    for (const span of strips) span.include(area);
  });
  for (const [i, entry] of entries.entries()) result[entry.index]!.range = strips[i]!.range(extent);
}

export async function resolveAreas<T extends Sheet>(sheets: T[], { references, index }: WorksheetProbe,
  measure: (sheet: T, include: (area: Rectangle) => void) => Promise<void>, maximum: number): Promise<Selection[]> {
  const visible = sheets.filter(sheet => sheet.type === 'worksheet' && sheet.state === 'visible');
  const implicit = index === undefined ? visible.length === 1 ? visible[0] : undefined : sheets[index - 1];
  if (index !== undefined && !implicit) invalidSelection('sheet-invalid', 'The selected worksheet URI is outside the workbook.');
  const axes = new Map<T, { index: number; axis: Axis }[]>();
  const result = references.map(({ sheet, range, axis }, position) => {
    if (sheet === undefined && !implicit) {
      const options = visible.slice(0, 8).map(s => JSON.stringify(sheetReference(s.name))).join(', ');
      invalidSelection('sheet-required', 'Qualify the address with a worksheet name, e.g. Sales!A1.' +
        (options ? ' Visible worksheets: ' + options + (visible.length > 8 ? ', …' : '') : ' Read index.txt for worksheet names.'));
    }
    const target = sheet === undefined ? implicit : sheets.find(s => s.name === sheet);
    if (!target || target.type !== 'worksheet') invalidSelection('sheet-invalid', 'Unknown worksheet. Read index.txt for the exact worksheet names.');
    if (index !== undefined && target !== implicit) invalidSelection('sheet-invalid', 'The range refers to a different worksheet. Use the workbook root URI.');
    if (axis) {
      const entries = axes.get(target) ?? [];
      entries.push({ index: position, axis });
      axes.set(target, entries);
    }
    return { sheet: target.name, ...(range && { range }) };
  });
  for (const [sheet, entries] of axes) await measureAxes(entries, include => measure(sheet, include), result);
  for (const entry of result) if (entry.range) entry.range = closedRange(entry.range, maximum).address;
  return result;
}
