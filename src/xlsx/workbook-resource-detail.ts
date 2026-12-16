import { resourceReport } from '../resource-report.js';
import { chartGrid } from '../office/office-chart-grid.js';
import type { Selection } from '../grid-types.js';
import { parseRange, workbookAudit, worksheetDetailExtent } from '../grid.js';
import { normalizeSelection } from '../selection.js';
import type { ResourceState, TextResource } from '../resource-types.js';
import type { DocumentResources } from '../document-resources.js';
import { jsonLines, resourceDigest } from '../resource-payloads.js';
import { asText, fail, label, linesByteLength, safeLines } from '../resource-projection-utils.js';
import { readWorkbookEvidence } from './workbook-evidence.js';
import { RECALCULATED_WORKBOOK, workbookAuditRoute, parseWorksheetRoute, worksheetDataRoute, worksheetReadingRoute } from './workbook-routes.js';

export type WorkbookReadingResources = Pick<DocumentResources, 'config' | 'registry'>;

export function normalizeWorkbookSelection(owner: WorkbookReadingResources, state: ResourceState, selection: Selection): Selection {
  const selected = normalizeSelection(state.format, selection, owner.config);
  if (!selected?.sheet) fail('INVALID_ARGUMENT', 'A worksheet selection requires the exact sheet name.');
  return selected;
}

export async function readFrozenSheet(owner: WorkbookReadingResources, state: ResourceState, route: string,
  index: number, signal?: AbortSignal) {
  const stored = state.resources[route];
  if (!stored) return undefined;
  owner.registry.verify(stored);
  const leaf = asText(stored), evidence = leaf.workbookEvidence;
  const worksheet = evidence?.sheets[evidence.sheets.length === 1 ? 0 : index - 1];
  if (!worksheet) return undefined;
  const book = await readWorkbookEvidence(owner.registry, state, { ...evidence!, sheets: [worksheet] }, signal);
  const sheet = book.sheets[0];
  return sheet && sheet.expanded !== false ? { leaf, book, sheet } : undefined;
}

export function detailSelection(owner: WorkbookReadingResources, state: ResourceState, route: string) {
  const auditMatch = workbookAuditRoute.exec(route);
  if (auditMatch) {
    return { prefix: auditMatch[1] ?? '', index: 0, selection: {} as Selection, address: undefined, workbookAuditOnly: true as const };
  }
  const match = parseWorksheetRoute(route);
  if (match?.kind !== 'detail') fail('RESOURCE_NOT_FOUND', 'The worksheet detail route does not exist.');
  const { prefix, selector, address, range, chart } = match;
  const index = Number(selector);
  const sheet = state.workbook?.sheetNames[index - 1];
  if (!sheet) fail('RESOURCE_NOT_FOUND', 'The worksheet route is outside the frozen workbook inventory.');
  const selection = normalizeWorkbookSelection(owner, state, { sheet, range: range ?? address });
  return { prefix, index, selection, address, chart, workbookAuditOnly: false as const };
}

function encloses(have: ReturnType<typeof parseRange>, want: ReturnType<typeof parseRange>): boolean {
  return want.firstRow >= have.firstRow && want.lastRow <= have.lastRow
    && want.firstCol >= have.firstCol && want.lastCol <= have.lastCol;
}

function sqrefContainsCell(sqref: string, want: ReturnType<typeof parseRange>): boolean {
  for (const token of sqref.trim().split(/\s+/u)) {
    if (!token) continue;
    try {
      if (encloses(parseRange(token), want)) return true;
    } catch {
      // ignore non-A1 or unsupported sqref token
    }
  }
  return false;
}

export async function frozenDetail(owner: WorkbookReadingResources, state: ResourceState,
  request: ReturnType<typeof detailSelection>, signal?: AbortSignal) {
  const { prefix, index, selection } = request;
  if (request.workbookAuditOnly) {
    const rootRoute = `${prefix}reading.txt`;
    const stored = state.resources[rootRoute];
    if (!stored) return undefined;
    owner.registry.verify(stored);
    const leaf = asText(stored);
    if (!leaf.workbookEvidence) return undefined;
    const book = await readWorkbookEvidence(owner.registry, state, leaf.workbookEvidence, signal);
    return { leaf, book, sheet: book.sheets[0], route: rootRoute };
  }
  const want = selection.range ? parseRange(selection.range) : undefined;
  const candidates = [
    ...(selection.range ? [worksheetReadingRoute(index, selection.range, prefix)] : []),
    worksheetReadingRoute(index, undefined, prefix), prefix + 'reading.txt',
  ];
  if (request.chart && selection.range) candidates.splice(1);
  if (want && !request.chart) {
    const folder = `${prefix}sheets/${index}/ranges/`;
    for (const route of Object.keys(state.resources).sort()) {
      if (!route.startsWith(folder) || candidates.includes(route)) continue;
      const match = parseWorksheetRoute(route);
      if (match?.leaf === 'reading.txt' && match.range && encloses(parseRange(match.range), want)) candidates.push(route);
    }
  }
  for (const route of candidates) {
    const stored = await readFrozenSheet(owner, state, route, index, signal);
    if (!stored) continue;
    const { leaf, sheet } = stored;
    if (request.chart && !sheet.objects?.flatMap(item => item.drawing?.charts ?? [])[request.chart - 1]?.rows?.length) continue;
    const frozen = leaf.workbookEvidence?.selection?.range ?? sheet.selectedRange;
    const sheetRange = leaf.workbookSheets?.find(item => item.index === index)?.range;
    const have = frozen ? parseRange(frozen) : worksheetDetailExtent(sheet, sheetRange);
    if (!want || (have && encloses(have, want))) return { ...stored, route };
  }
  return undefined;
}

export async function workbookDetail(owner: WorkbookReadingResources, state: ResourceState, route: string, signal?: AbortSignal): Promise<TextResource> {
  const request = detailSelection(owner, state, route);
  const frozen = await frozenDetail(owner, state, request, signal);
  if (!frozen) fail('RESOURCE_NOT_FOUND', 'The requested worksheet, cell or range is outside the frozen workbook readings.');
  const { book, sheet } = frozen;
  const { address, selection, prefix, index } = request;
  if (!request.workbookAuditOnly && request.chart) {
    const chart = sheet?.objects?.flatMap(item => item.drawing?.charts ?? [])[request.chart - 1];
    const value = chartGrid(chart, route, { maxCellCharacters: state.recipe.lineWidth, maxLineChars: state.recipe.lineWidth,
      maxRangeCells: owner.config.maxRangeCells,
      maxViewBytes: owner.config.maxArtifactBytes, cellPath: () => worksheetDataRoute(index, selection.range, prefix) });
    if (!value) fail('RESOURCE_NOT_FOUND', 'No chart series data is available at this location.');
    return { ...value, digest: resourceDigest(value) };
  }
  let raw: unknown;
  if (request.workbookAuditOnly) {
    raw = workbookAudit(book, { selection: {}, maxRangeCells: owner.config.maxRangeCells });
  } else if (address && sheet) {
    const baseCell = sheet.cells?.find(cell => cell.address === address) ?? { address, kind: 'missing' };
    const want = parseRange(address);
    const anchoredImages = (sheet.objects ?? []).flatMap(obj => obj.drawing?.pictures ?? []).filter(picture =>
      picture.range && encloses(parseRange(picture.range), want));
    const validations = (sheet.dataValidations ?? []).filter(rule => sqrefContainsCell(rule.sqref, want));
    const conditionalFormats = (sheet.conditionalFormattings ?? []).filter(cf => sqrefContainsCell(cf.sqref, want));
    let recalculatedValue: unknown;
    if (!prefix) {
      const recalcSheet = await readFrozenSheet(owner, state, `${RECALCULATED_WORKBOOK}reading.txt`, index, signal)
        ?? await readFrozenSheet(owner, state, worksheetReadingRoute(index, undefined, RECALCULATED_WORKBOOK), index, signal);
      const recalcCell = recalcSheet?.sheet.cells?.find(cell => cell.address === address);
      if (recalcCell && 'value' in recalcCell) recalculatedValue = recalcCell.value;
    }
    raw = {
      ...baseCell,
      ...(recalculatedValue !== undefined ? { recalculatedValue } : {}),
      ...(anchoredImages.length ? { anchoredImages } : {}),
      ...(validations.length ? { dataValidations: validations } : {}),
      ...(conditionalFormats.length ? { conditionalFormattings: conditionalFormats } : {}),
    };
  } else {
    raw = workbookAudit(book, { selection, maxRangeCells: owner.config.maxRangeCells });
  }
  if (!address) raw = resourceReport(state, frozen.leaf, { ...frozen.leaf.reportSections, workbook: raw });
  const lines = safeLines(Array.from(jsonLines(raw)), state.recipe.lineWidth).lines;
  if (linesByteLength(lines) > owner.config.maxArtifactBytes) fail('TOO_LARGE', 'Worksheet JSON exceeds its view budget.');
  const value: TextResource = {
    type: 'text', lines, raw,
    selection: request.workbookAuditOnly ? 'workbook audit' : address ? 'cell ' + address : label(state.format, undefined, selection),
    representation: request.workbookAuditOnly ? 'workbook-audit-v5' : address ? 'cell-audit-v4' : 'worksheet-audit-v5',
    references: [], alerts: [],
    processedUnits: 1, totalUnits: 1,
  };
  return { ...value, digest: resourceDigest(value) };
}
