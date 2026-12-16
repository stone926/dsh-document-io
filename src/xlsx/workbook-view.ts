import type { DocumentResources } from '../document-resources.js';
import type { BoundResource } from '../resource-types.js';
import type { RenderBatchResult, Selection, ServiceArgs } from '../service-types.js';
import { isWorkbook } from '../document-formats.js';
import { parseResourceUri } from '../resource-uri.js';
import { fail } from '../resource-projection-utils.js';
import { closedRange, invalidSelection } from '../selection.js';
import { checkAreaBudget, type WorksheetReference } from '../view/worksheet-reference.js';
import { parseWorksheetRoute } from './workbook-routes.js';
import { normalizeWorkbookSelection } from './workbook-resource-detail.js';
import { ensureWorkbookInventory, ensureWorkbookSheets, recordWorkbookInventory } from './workbook-resources.js';

type WorkbookSelectionResources = Pick<DocumentResources, 'config' | 'registry' | 'service' | 'flights' | 'bind'>;

export async function resolveWorkbookSelections(owner: WorkbookSelectionResources, bound: BoundResource,
  references: WorksheetReference[]): Promise<Selection[]> {
  const { args, state } = bound;
  if (!isWorkbook(state.format)) invalidSelection('range-invalid', 'range applies only to XLS and XLSX workbooks');
  const match = args.resourceUri && parseWorksheetRoute(parseResourceUri(args.resourceUri).route);
  const index = match ? Number(match.selector) : undefined;
  let names: string[], selections: Selection[];
  if (references[0]?.allSheets) {
    if (index !== undefined || references.length !== 1) invalidSelection('range-invalid', 'Search all worksheets from the workbook root.');
    bound.state = await ensureWorkbookSheets(owner, bound, args.signal);
    const { sheetNames, chartSheets } = bound.state.workbook!;
    names = sheetNames;
    selections = names.flatMap((sheet, i) => chartSheets?.includes(i + 1) ? [] : [{ sheet }]);
    if (!selections.length) invalidSelection('sheet-invalid', 'This workbook has no searchable worksheets.');
  } else if (index !== undefined || references.some(ref => !ref.sheet || ref.axis)) {
    const result = await owner.service.workbookInventory(bound.source, state.format, state.source.sourceHash,
      state.recipe.backend ?? undefined, args.signal, { references, index });
    names = result.sheetNames;
    selections = result.selections!;
    bound.state = await recordWorkbookInventory(owner, state, names, args.signal);
  } else {
    bound.state = await ensureWorkbookInventory(owner, bound, args.signal);
    names = bound.state.workbook!.sheetNames;
    selections = references;
  }
  const order = new Map(names.map((name, i) => [name, i]));
  const unique = new Map<string, Selection>();
  let cells = 0;
  for (const entry of selections) {
    const selection = normalizeWorkbookSelection(owner, bound.state, entry);
    if (!order.has(selection.sheet!)) invalidSelection('sheet-invalid', 'Unknown worksheet. Read index.txt for the exact worksheet names.');
    const key = JSON.stringify(selection);
    if (unique.has(key)) continue;
    if (selection.range) cells += closedRange(selection.range, owner.config.maxRangeCells).cells;
    checkAreaBudget(cells, owner.config.maxRangeCells);
    unique.set(key, selection);
  }
  return [...unique.values()].sort((a, b) => order.get(a.sheet!)! - order.get(b.sheet!)!);
}

export async function renderWorksheetView(owner: WorkbookSelectionResources, bound: BoundResource, args: ServiceArgs,
  maxImages: number): Promise<RenderBatchResult> {
  if (!args.worksheetReferences) return owner.service.renderWorksheetAreas(bound.args);
  const selections = await resolveWorkbookSelections(owner, bound, args.worksheetReferences);
  if (selections.length > maxImages) fail('TOO_LARGE', 'Select fewer worksheet areas to stay within the image count limit.');
  const items: RenderBatchResult['items'] = [];
  const missingFonts = new Set<string>();
  let remaining = args.maxTotalImageBytes ?? owner.config.maxArtifactBytes;
  for (const selection of selections) {
    if (remaining < 1 || items.length >= maxImages) fail('TOO_LARGE', 'The worksheet renders exceed the image budget.');
    const batch = await owner.service.renderWorksheetAreas({ ...bound.args, selection, worksheetReferences: undefined,
      maxImages: maxImages - items.length, maxTotalImageBytes: remaining });
    for (const item of batch.items) {
      remaining -= item.image.byteLength;
      items.push(item);
    }
    for (const font of batch.missingFonts ?? []) missingFonts.add(font);
  }
  return { items, missingFonts: [...missingFonts], dpi: items[0]?.dpi, pageCount: bound.state.workbook?.sheetNames.length };
}
