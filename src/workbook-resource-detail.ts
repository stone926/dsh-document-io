import type { Selection } from './grid-types.js';
import { parseRange, workbookAudit, worksheetDetailExtent } from './grid.js';
import { normalizeSelection } from './selection.js';
import type { ResourceState, TextResource } from './resource-types.js';
import type { DocumentResources } from './document-resources.js';
import { jsonLines, resourceDigest } from './resource-payloads.js';
import { asText, fail, label, linesBytes, safeLines } from './resource-projection-utils.js';
import { readWorkbookEvidence } from './workbook-evidence.js';
import { workbookDetailRoute, workbookReadingRoute, worksheetReadingRoute } from './workbook-routes.js';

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
  const match = workbookDetailRoute.exec(route);
  if (!match) fail('RESOURCE_NOT_FOUND', 'The worksheet detail route does not exist.');
  const [, prefix = '', rawIndex, address, start, end] = match;
  const index = Number(rawIndex);
  const sheet = state.workbook?.sheetNames[index - 1];
  if (!sheet) fail('RESOURCE_NOT_FOUND', 'The worksheet route is outside the frozen workbook inventory.');
  const selection = normalizeWorkbookSelection(owner, state, { sheet, range: start && end ? start + ':' + end : address });
  return { prefix, index, selection, address };
}

function encloses(have: ReturnType<typeof parseRange>, want: ReturnType<typeof parseRange>): boolean {
  return want.firstRow >= have.firstRow && want.lastRow <= have.lastRow
    && want.firstCol >= have.firstCol && want.lastCol <= have.lastCol;
}

export async function frozenDetail(owner: WorkbookReadingResources, state: ResourceState,
  request: ReturnType<typeof detailSelection>, signal?: AbortSignal) {
  const { prefix, index, selection } = request;
  const want = selection.range ? parseRange(selection.range) : undefined;
  const candidates = [
    ...(selection.range ? [worksheetReadingRoute(index, selection.range, prefix)] : []),
    worksheetReadingRoute(index, undefined, prefix), prefix + 'reading.txt',
  ];
  if (want) {
    const folder = prefix + 'sheets/s' + index + '/ranges/';
    for (const route of Object.keys(state.resources).sort()) {
      if (!route.startsWith(folder) || candidates.includes(route)) continue;
      const match = workbookReadingRoute.exec(route);
      if (match?.[5] === 'reading' && encloses(parseRange(match[3] + ':' + match[4]), want)) candidates.push(route);
    }
  }
  for (const route of candidates) {
    const stored = await readFrozenSheet(owner, state, route, index, signal);
    if (!stored) continue;
    const { leaf, sheet } = stored;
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
  const { address, selection } = request;
  let raw: unknown;
  if (address) {
    const baseCell = sheet.cells?.find(cell => cell.address === address) ?? { address, kind: 'missing' };
    const want = parseRange(address);
    const anchoredImages = (sheet.objects ?? []).flatMap(obj => obj.drawing?.pictures ?? []).filter(picture =>
      picture.range && encloses(parseRange(picture.range), want));
    raw = anchoredImages.length ? { ...baseCell, anchoredImages } : baseCell;
  } else {
    raw = workbookAudit(book, { selection, maxRangeCells: owner.config.maxRangeCells });
  }
  const lines = safeLines(Array.from(jsonLines(raw)), state.recipe.lineWidth).lines;
  if (linesBytes(lines).length > owner.config.maxViewBytes) fail('TOO_LARGE', 'Worksheet JSON exceeds its view budget.');
  const value: TextResource = {
    type: 'text', lines, raw,
    selection: address ? 'cell ' + address : label(state.format, undefined, selection),
    representation: address ? 'cell-audit-v4' : 'worksheet-ir-v4', references: [], alerts: [],
    processedUnits: 1, totalUnits: 1,
  };
  return { ...value, digest: resourceDigest(value) };
}
