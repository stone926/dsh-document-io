import { jsonLines, resourceDigest } from './resource-payloads.js';
import type { DocumentConfig, DerivedArtifact } from './service-types.js';
import type {
  ResourceState, TextResource, PublishedResource, BoundResource, ResourceAlert, UnitSpan,
} from './resource-types.js';
import type { WorkbookIR, LineBlock, WorksheetReading } from './grid-types.js';
import { jsonBytes } from './resource-registry.js';
import { normalizeSelection } from './selection.js';
import { projectWorkbook, formulaLegend, workbookAudit, parseRange } from './grid.js';
import { gridCoverageAlert } from './reading-semantics.js';
import type { LineExtent } from './reading-facts.js';
import { recalculateWorkbook } from './workbook-recalculator.js';
import { mergeRecalculatedWorkbook } from './workbook-results.js';
import { asText, fail, label, linesBytes, safeLines } from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';

type WorkbookReadingResources = Pick<DocumentResources, 'config' | 'registry' | 'materializeEbookText'>;
type WorkbookRecalculation = WorkbookReadingResources & Pick<DocumentResources, 'service' | 'flights' | 'ensureUnit' | 'project'>;

export const workbookDetailRoute = /^(recalculated\/)?sheets\/s([1-9]\d*)\/(?:data\.json|cells\/([A-Z]+[1-9]\d*)\.json|ranges\/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)\/data\.json)$/u;

function worksheetLeaf(
  root: string[],
  blocks: LineBlock[],
  sheet: WorksheetReading,
  raw: WorkbookIR,
  format: 'xls' | 'xlsx',
  route: string,
  alerts: ResourceAlert[],
): TextResource {
  const lines = root.slice(sheet.startLine - 1, sheet.endLine);
  if (sheet.hasFormulas) lines.unshift(formulaLegend(raw, format, route));
  const shift = (sheet.hasFormulas ? 2 : 1) - sheet.startLine;
  const move = <T extends LineExtent>(extent: T): T => ({
    ...extent, startLine: extent.startLine + shift, endLine: extent.endLine + shift,
  });
  const scoped = move({ ...sheet, rows: sheet.rows.map(item => ({ ...item, startLine: item.startLine + shift })),
    header: sheet.header && move(sheet.header) });
  const selection = { sheet: sheet.name, ...(raw.selection?.range ? { range: raw.selection.range } : {}) };
  const sheetRaw = { ...raw, selection, sheets: [raw.sheets[sheet.index - 1]!] };
  return { type: 'text', lines, blocks: blocks.filter(item => item.startLine >= sheet.startLine
    && item.endLine <= sheet.endLine).map(move), workbookSheets: [scoped],
    selection: label(format, undefined, selection), representation: 'worksheet-cell-records-v1', references: [],
    alerts, raw: sheetRaw, units: { kind: 'sheet', total: raw.sheets.length, spans: [
      { unit: sheet.index, label: sheet.name, startLine: scoped.startLine, endLine: scoped.endLine },
    ] }, processedUnits: 1, totalUnits: 1 };
}

export function projectWorkbookResources(
  config: DocumentConfig, state: ResourceState, book: WorkbookIR, prefix: string,
  alerts: ResourceAlert[], resources: [string, PublishedResource][],
) {
  const format = state.format === 'xlsx' ? 'xlsx' : 'xls';
  const grid = projectWorkbook(book, { ...config.grid, selection: state.recipe.selection,
    maxLineChars: config.maxLineChars, maxViewBytes: config.maxViewBytes,
    maxRangeCells: config.maxRangeCells, workbookFormat: format, route: `${prefix}reading.txt` });
  const { lines, index: { blocks }, coverage, sheets } = grid;
  const sheetSpans: UnitSpan[] = [];
  alerts.push(...grid.warnings.map(gridCoverageAlert));
  for (const sheet of grid.sheets) {
    const range = state.recipe.selection?.range;
    const suffix = range ? `/ranges/${range.includes(':') ? range.replace(':', '-') : `${range}-${range}`}/grid.txt`
      : '/reading.txt';
    const route = `sheets/s${sheet.index}${suffix}`;
    resources.push([route, worksheetLeaf(lines, blocks, sheet, book, format, `${prefix}${route}`, alerts)]);
    sheetSpans.push({ unit: sheet.index, startLine: sheet.startLine, endLine: sheet.endLine, label: sheet.name });
  }
  return { lines, blocks, coverage, sheets, sheetSpans };
}

export function workbookRoute(route: string) {
  return /^(?:recalculated\/)?(?:reading\.txt$|sheets\/)/.test(route);
}

export async function freezeWorkbook(owner: Pick<DocumentResources, 'registry'>, state: ResourceState, view: TextResource, resources: [string, PublishedResource][]) {
  const freeze = async (resource: TextResource) => {
    resource.rawArtifact = await owner.registry.putBytes(state, Buffer.from(JSON.stringify(resource.raw)), 'json');
    delete resource.raw;
  };
  await freeze(view);
  for (const [, resource] of resources) if (resource.type === 'text' && resource.workbookSheets) await freeze(resource);
}

export async function workbookDetail(owner: WorkbookReadingResources, state: ResourceState, route: string): Promise<TextResource> {
  const match = workbookDetailRoute.exec(route);
  if (!match) fail('RESOURCE_NOT_FOUND', 'The worksheet detail route does not exist.');
  const [, prefix = '', index, address, start, end] = match;
  const leaf = state.resources[`${prefix}reading.txt`];
  if (!leaf) fail('RESOURCE_NOT_FOUND', 'Read the workbook to establish its frozen reading first.');
  owner.registry.verify(leaf);
  const root = await owner.materializeEbookText(state, asText(leaf), true);
  const book = root.raw as WorkbookIR;
  const sheet = book.sheets[Number(index) - 1];
  if (!sheet || sheet.expanded === false) fail('RESOURCE_NOT_FOUND', 'The worksheet is outside this frozen selection.');
  const range = start && end ? `${start}:${end}` : undefined;
  const selected = normalizeSelection(state.format, { sheet: sheet.name, range: range ?? address }, owner.config)!;
  const bounds = sheet.selectedRange ?? state.recipe.selection?.range ?? sheet.contentRange
    ?? root.workbookSheets?.find(item => item.index === Number(index))?.range;
  if (selected.range) {
    if (!bounds) fail('RESOURCE_NOT_FOUND', 'The requested cell or range is outside this frozen selection.');
    const want = parseRange(selected.range), have = parseRange(bounds);
    if (want.firstRow < have.firstRow || want.lastRow > have.lastRow
      || want.firstCol < have.firstCol || want.lastCol > have.lastCol) {
      fail('RESOURCE_NOT_FOUND', 'The requested cell or range is outside this frozen selection.');
    }
  }
  const raw = address ? sheet.cells?.find(cell => cell.address === address) ?? { address, kind: 'missing' }
    : workbookAudit(book, { selection: range ? selected : { sheet: sheet.name, range: sheet.selectedRange },
      maxRangeCells: owner.config.maxRangeCells });
  const lines = safeLines(Array.from(jsonLines(raw)), state.recipe.lineWidth).lines;
  if (linesBytes(lines).length > owner.config.maxViewBytes) fail('TOO_LARGE', 'Worksheet JSON exceeds its view budget.');
  const value: TextResource = {
    type: 'text', lines, raw,
    selection: address ? `cell ${address}` : label(state.format, undefined, selected),
    representation: address ? 'cell-audit-v4' : 'worksheet-ir-v4', references: [], alerts: [],
    processedUnits: 1, totalUnits: 1,
  };
  return { ...value, digest: resourceDigest(value) };
}

export async function recalculateResourceWorkbook(owner: WorkbookRecalculation, bound: BoundResource, signal?: AbortSignal) {
  return owner.flights.run(`${bound.state.mount}:recalculate`, async sharedSignal => {
    await owner.ensureUnit(bound, sharedSignal);
    return owner.registry.locked(bound.state.mount, async current => {
      if (current.resources['recalculated/reading.txt']) return current;
      owner.registry.verify(current.resources['reading.txt']);
      const reading = await owner.materializeEbookText(current, asText(current.resources['reading.txt']), true);
      const original = reading.raw as WorkbookIR;
      if (!original.sheets.some(sheet => sheet.cells?.some(cell => cell.kind === 'formula'))) fail('INVALID_ARGUMENT', 'The selected workbook resource contains no formulas.');
      const calculated = await recalculateWorkbook(owner.service, bound.source, current.recipe.selection ?? undefined, sharedSignal);
      const raw = mergeRecalculatedWorkbook(original, calculated.raw, calculated.metadata);
      const parsed: DerivedArtifact = { metadata: { format: 'xlsx', warnings: [], coverage: {} }, artifacts: { 'document.json': jsonBytes(raw) } };
      const projection = owner.project(current, parsed, [], 'recalculated/');
      await freezeWorkbook(owner, current, projection.view, projection.resources);
      for (const [route, resource] of projection.resources) owner.registry.publish(current, route, resource);
      owner.registry.publish(current, 'recalculated/reading.txt', projection.view);
      return current;
    }, sharedSignal);
  }, signal);
}
