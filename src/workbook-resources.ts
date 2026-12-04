import { jsonLines, resourceDigest } from './resource-payloads.js';
import type { DocumentConfig, DerivedArtifact } from './service-types.js';
import type {
  ResourceState, TextResource, PublishedResource, BoundResource, ResourceAlert, UnitSpan,
} from './resource-types.js';
import type { WorkbookIR, LineBlock, WorksheetReading, Selection } from './grid-types.js';
import { jsonBytes } from './resource-registry.js';
import { normalizeSelection } from './selection.js';
import { projectWorkbook, formulaLegend, workbookAudit, parseRange, worksheetDetailExtent } from './grid.js';
import { gridCoverageAlert } from './reading-semantics.js';
import type { LineExtent } from './reading-facts.js';
import { recalculateWorkbook } from './workbook-recalculator.js';
import { mergeRecalculatedWorkbook } from './workbook-results.js';
import { asText, fail, label, linesBytes, safeLines } from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';
import { readWorkbookEvidence, storeWorkbookEvidence } from './workbook-evidence.js';

type WorkbookReadingResources = Pick<DocumentResources, 'config' | 'registry'>;
type WorkbookRecalculation = WorkbookReadingResources & Pick<DocumentResources, 'service' | 'flights' | 'ensureUnit' | 'project' | 'materializeEbookText'>;

export const workbookDetailRoute = /^(recalculated\/)?sheets\/s([1-9]\d*)\/(?:data\.json|cells\/([A-Z]+[1-9]\d*)\.json|ranges\/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)\/data\.json)$/u;

function worksheetSelection(name: string, workbook?: Selection): Selection {
  return { sheet: name, ...(workbook?.range ? { range: workbook.range } : {}) };
}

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
  const selection = worksheetSelection(sheet.name, raw.selection);
  return { type: 'text', lines, blocks: blocks.filter(item => item.startLine >= sheet.startLine
    && item.endLine <= sheet.endLine).map(move), workbookSheets: [scoped],
    selection: label(format, undefined, selection), representation: 'worksheet-cell-records-v1', references: [],
    alerts, units: { kind: 'sheet', total: raw.sheets.length, spans: [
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
  const { lines, index: { blocks }, coverage, sheets, unreadSheets } = grid;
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
  return { lines, blocks, coverage, sheets, unreadSheets, sheetSpans };
}

export function workbookRoute(route: string) {
  return /^(?:recalculated\/)?(?:reading\.txt$|sheets\/)/.test(route);
}

export async function freezeWorkbook(owner: Pick<DocumentResources, 'registry'>, state: ResourceState, view: TextResource,
  resources: [string, PublishedResource][], signal?: AbortSignal) {
  const book = view.raw as WorkbookIR;
  const evidence = await storeWorkbookEvidence(owner.registry, state, book, signal);
  view.workbookEvidence = evidence;
  delete view.raw;
  for (const [, resource] of resources) {
    const sheet = resource.type === 'text' && resource.workbookSheets?.[0];
    if (!sheet) continue;
    resource.workbookEvidence = { metadata: evidence.metadata, sheets: [evidence.sheets[sheet.index - 1]!],
      selection: worksheetSelection(sheet.name, book.selection) };
  }
}

export async function workbookDetail(owner: WorkbookReadingResources, state: ResourceState, route: string, signal?: AbortSignal): Promise<TextResource> {
  const match = workbookDetailRoute.exec(route);
  if (!match) fail('RESOURCE_NOT_FOUND', 'The worksheet detail route does not exist.');
  const [, prefix = '', index, address, start, end] = match;
  const leaf = state.resources[`${prefix}reading.txt`];
  if (!leaf) fail('RESOURCE_NOT_FOUND', 'Read the workbook to establish its frozen reading first.');
  owner.registry.verify(leaf);
  const root = asText(leaf), evidence = root.workbookEvidence;
  if (!evidence) fail('RESOURCE_NOT_FOUND', 'The frozen workbook has no stored worksheet structure.');
  const sheetArtifact = evidence.sheets[Number(index) - 1];
  if (!sheetArtifact) fail('RESOURCE_NOT_FOUND', 'The worksheet is outside this frozen selection.');
  const book = await readWorkbookEvidence(owner.registry, state, { ...evidence, sheets: [sheetArtifact] }, signal);
  const sheet = book.sheets[0];
  if (!sheet || sheet.expanded === false) fail('RESOURCE_NOT_FOUND', 'The worksheet is outside this frozen selection.');
  const range = start && end ? `${start}:${end}` : undefined;
  const selected = normalizeSelection(state.format, { sheet: sheet.name, range: range ?? address }, owner.config)!;
  if (selected.range) {
    const frozen = sheet.selectedRange ?? state.recipe.selection?.range;
    const have = frozen ? parseRange(frozen) : worksheetDetailExtent(sheet, root.workbookSheets?.find(item => item.index === Number(index))?.range);
    const want = parseRange(selected.range);
    if (!have || want.firstRow < have.firstRow || want.lastRow > have.lastRow
      || want.firstCol < have.firstCol || want.lastCol > have.lastCol) {
      fail('RESOURCE_NOT_FOUND', 'The requested cell or range is outside this frozen selection.');
    }
  }
  let raw: unknown;
  if (address) {
    const baseCell = sheet.cells?.find(cell => cell.address === address) ?? { address, kind: 'missing' };
    const want = parseRange(address);
    const anchoredImages = (sheet.objects ?? []).flatMap(obj => obj.drawing?.pictures ?? []).filter(picture => {
      if (!picture.range) return false;
      const box = parseRange(picture.range);
      return want.firstRow >= box.firstRow && want.firstRow <= box.lastRow
        && want.firstCol >= box.firstCol && want.firstCol <= box.lastCol;
    });
    raw = anchoredImages.length ? { ...baseCell, anchoredImages } : baseCell;
  } else {
    raw = workbookAudit(book, { selection: range ? selected : { sheet: sheet.name, range: sheet.selectedRange },
      maxRangeCells: owner.config.maxRangeCells });
  }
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
      await freezeWorkbook(owner, current, projection.view, projection.resources, sharedSignal);
      for (const [route, resource] of projection.resources) owner.registry.publish(current, route, resource);
      owner.registry.publish(current, 'recalculated/reading.txt', projection.view);
      return current;
    }, sharedSignal);
  }, signal);
}
