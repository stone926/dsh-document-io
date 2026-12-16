import { buildIssuesLedger } from '../resource-issues.js';
import type { WorkbookFormat } from '../document-formats.js';
import type { DocumentConfig, DerivedArtifact, ParseMetadata } from '../service-types.js';
import type { ResourceState, TextResource, BoundResource, ResourceAlert } from '../resource-types.js';
import type { WorkbookIR, Selection } from '../grid-types.js';
import { jsonBytes, parseResourceUri } from '../resource-registry.js';
import { projectWorkbook, workbookAudit } from '../grid.js';
import { recalculateWorkbook } from './workbook-recalculator.js';
import { mergeFrozenRangeCells, mergeRecalculatedWorkbook } from './workbook-results.js';
import { formulaLegend } from '../formula-legend.js';
import { asText, fail, label, readingExtractionAlerts, ref } from '../resource-projection-utils.js';
import type { DocumentResources } from '../document-resources.js';
import { prepareEmbeddedOfficeReferences, type EmbeddedOfficeReference } from '../office/embedded-office-resources.js';
import { worksheetSelections, workbookWarnings } from './xlsx-projections.js';
import { readWorkbookEvidence, storeWorkbookEvidence, type SharedSheetFiles } from './workbook-evidence.js';
import { gridCoverageAlert } from '../reading-semantics.js';
import { takeDecodedStructure } from '../decoded-structure.js';
import { lineRange, type LineExtent } from '../reading-facts.js';
import { followsDocumentAlias, READING_VERSION } from '../resource-binding.js';
import { RECALCULATED_WORKBOOK, workbookAuditRoute, parseWorksheetRoute,
  worksheetDirectory, worksheetReadingRoute } from './workbook-routes.js';
import { buildCompactSourceMap, buildWorkbookIndex } from '../resource-index.js';

import { detailSelection, frozenDetail, normalizeWorkbookSelection, readFrozenSheet,
  type WorkbookReadingResources } from './workbook-resource-detail.js';

import { parseWorkbookImagesManifest, WORKBOOK_IMAGES_MANIFEST, workbookImageArtifactKey } from './xlsx-rich-images.js';
import { imageExtension } from '../image/image-delivery.js';
import type { ImageResource } from '../resource-types.js';
import { workbookHiddenSummary } from './workbook-hidden.js';
import { splitRouteBases, type ContentMode } from '../resource-uri.js';

export async function publishWorkbookMediaImages(
  owner: Pick<DocumentResources, 'registry'>,
  state: ResourceState,
  artifacts: Readonly<Record<string, Buffer>>,
  signal?: AbortSignal,
): Promise<void> {
  const manifestBytes = artifacts[WORKBOOK_IMAGES_MANIFEST];
  if (!manifestBytes) return;
  const entries = parseWorkbookImagesManifest(manifestBytes);
  const storedByFile = new Map<string, string>();
  for (const item of entries) {
    const key = workbookImageArtifactKey(item);
    const raw = artifacts[key];
    if (!raw) continue;
    let artifact = storedByFile.get(item.file);
    if (!artifact) {
      artifact = await owner.registry.putBytes(state, raw, imageExtension(item.mimeType));
      storedByFile.set(item.file, artifact);
    }
    const imageResource: ImageResource = {
      type: 'image',
      artifact,
      imageHash: item.sha256,
      evidenceKind: 'embedded-asset',
      selection: `sheet ${item.sheetIndex} figure ${item.figureId}`,
      metadata: {
        width: item.width,
        height: item.height,
        mimeType: item.mimeType,
        renderer: 'embedded-asset',
        warnings: [],
        pageKind: 'embedded-asset',
      },
    };
    owner.registry.publish(state, item.route, imageResource, true);
    const metaRoute = 'meta/' + item.route.replace(/\/image\.png$/, '/record.json');
    const meta = {
      sheetIndex: item.sheetIndex,
      figureId: item.figureId,
      target: item.target,
      width: item.width,
      height: item.height,
      mimeType: item.mimeType,
      bytes: item.bytes,
      sha256: item.sha256,
      ...(item.alt ? { alt: item.alt } : {}),
      evidence: 'embedded-asset',
    };
    owner.registry.publish(state, metaRoute, {
      type: 'text',
      lines: JSON.stringify(meta, null, 2).split('\n'),
      raw: meta,
      selection: `sheet ${item.sheetIndex} figure ${item.figureId} provenance`,
      representation: 'figure-metadata-v4',
      references: [],
      alerts: [],
      processedUnits: 1,
      totalUnits: 1,
    }, true);
  }
}
export { workbookDetail } from './workbook-resource-detail.js';

type WorkbookSelectionResources = WorkbookReadingResources & Pick<DocumentResources, 'service' | 'flights' | 'bind'>;
type WorkbookRecalculationResources = WorkbookSelectionResources & Pick<DocumentResources, 'ensureUnit' | 'project'>;

// Office can materialize a BIFF chart sheet as a worksheet with a synthetic
// drawing anchor. That anchor has no corresponding cells in the source.
export function takeWorkbookStructure(parsed: DerivedArtifact): WorkbookIR {
  const book = takeDecodedStructure(parsed.artifacts['document.json']!) as WorkbookIR;
  for (const { name, order } of parsed.metadata.normalization?.sourceChartSheets ?? []) {
    const sheet = book.sheets[order - 1];
    if (sheet?.name === name) sheet.sourceChartSheet = true;
  }
  return book;
}

function workbookGrid(config: DocumentConfig, state: ResourceState, book: WorkbookIR, route: string,
  alerts: ResourceAlert[], selection: Selection, embeddedById?: ReadonlyMap<string, EmbeddedOfficeReference>, content: ContentMode = 'visible') {
  const lineWidth = state.recipe.lineWidth ?? config.readMaxLineLength;
  const grid = projectWorkbook(book, { selection, content,
    maxCellCharacters: lineWidth,
    maxLineChars: lineWidth, maxViewBytes: config.maxArtifactBytes,
    maxRangeCells: config.maxRangeCells, maxAuditBytes: config.maxArtifactBytes,
    workbookFormat: state.format === 'xlsx' ? 'xlsx' : 'xls', route,
    ...(embeddedById?.size ? { embeddedDocuments: embeddedById } : {}) });
  alerts.push(...grid.warnings.map(gridCoverageAlert));
  if (selection.sheet && grid.hasFormulas) {
    const converted = state.format === 'xls' || book.valueOrigin === 'normalized-file';
    alerts.push({
      code: 'WORKBOOK_FORMULA_LEGEND',
      severity: 'info',
      message: formulaLegend({ recalculated: !!book.recalculation, converted }),
      params: {
        ...(book.recalculation ? { recalculated: true } : {}),
        ...(converted ? { converted: true } : {}),
      },
    });
  }
  if (grid.selectionDetails && grid.sheets[0]) {
    alerts.push({
      code: 'WORKSHEET_SELECTION_DETAILS',
      severity: 'info',
      unit: { kind: 'sheet', index: grid.sheets[0].index },
      message: grid.selectionDetails,
      params: { details: grid.selectionDetails },
    });
  }
  return grid;
}

export function projectWorkbookResources(
  config: DocumentConfig, state: ResourceState, book: WorkbookIR, prefix: string, alerts: ResourceAlert[],
  embeddedById?: ReadonlyMap<string, EmbeddedOfficeReference>,
) {
  const { lines, index: { blocks }, coverage, sheets, unreadSheets, embeddedLines } =
    workbookGrid(config, state, book, prefix + 'reading.txt', alerts, {}, embeddedById);
  const sheetSpans = sheets.map(sheet => ({
    unit: sheet.index, startLine: sheet.startLine, endLine: sheet.endLine, label: sheet.name,
  }));
  const embeddedReferences = embeddedLines.map(item => ({
    ...ref(item.uri, `Embedded ${item.format.toUpperCase()} document`, 'text'),
    inline: item.inline,
    lines: [lineRange(item.line)],
  }));
  return { lines, blocks, coverage, sheets, unreadSheets, sheetSpans, embeddedReferences };
}

function assertWorkbookNames(state: ResourceState, names: string[]) {
  const known = state.workbook?.sheetNames;
  if (known && (known.length !== names.length || known.some((name, index) => names[index] !== name))) {
    fail('RESOURCE_REPRODUCTION_MISMATCH', 'Worksheet order or names differ from the frozen workbook inventory.');
  }
}

function workbookNames(state: ResourceState, book: WorkbookIR): string[] {
  const names = book.sheets.map(sheet => sheet.name);
  assertWorkbookNames(state, names);
  return names;
}

function followsWorkbookAlias(bound: BoundResource): boolean {
  const { resourceUri } = bound.args;
  return resourceUri !== undefined && followsDocumentAlias(parseResourceUri(resourceUri));
}

export async function recordWorkbookInventory(owner: WorkbookSelectionResources, state: ResourceState, sheetNames: string[],
  signal?: AbortSignal) {
  assertWorkbookNames(state, sheetNames);
  if (state.workbook) return state;
  return owner.registry.locked(state.mount, current => {
    assertWorkbookNames(current, sheetNames);
    current.workbook ??= { sheetNames };
    return current;
  }, signal);
}

export async function workbookContentResource(
  owner: WorkbookRecalculationResources,
  bound: BoundResource,
  route: string,
  selection?: Selection,
  signal?: AbortSignal,
): Promise<{ state: ResourceState; resource: TextResource }> {
  const { sourceBasis, contentBasis, rest } = splitRouteBases(route);
  const content: ContentMode = contentBasis ?? 'visible';
  const recalc = sourceBasis === 'recalculated';
  const basePrefix = recalc ? RECALCULATED_WORKBOOK : '';
  const sheetMatch = parseWorksheetRoute(route);
  let state = bound.state;

  if (selection?.sheet || sheetMatch?.kind === 'reading') {
    const targetSelection = selection?.sheet
      ? selection
      : (await ensureWorkbookInventory(owner, bound, signal), undefined);
    const baseRoute = targetSelection
      ? (await ensureWorkbookSelection(owner, { ...bound, state }, targetSelection, signal)).route
      : basePrefix + rest;
    const ensured = targetSelection
      ? await ensureWorkbookSelection(owner, { ...bound, state }, targetSelection, signal)
      : await ensureWorkbookSelection(owner, { ...bound, state }, baseRoute, signal);
    state = ensured.state;
    const effectiveRoute = recalc ? `${RECALCULATED_WORKBOOK}${ensured.route.replace(/^recalculated\//u, '')}` : ensured.route;
    if (recalc && !state.resources[effectiveRoute]) {
      state = await recalculateResourceWorkbook(owner, { ...bound, state }, signal, effectiveRoute);
    }
    const baseLeaf = state.resources[effectiveRoute];
    if (!baseLeaf || baseLeaf.type === 'image') fail('RESOURCE_NOT_FOUND', 'Workbook worksheet reading is unavailable.');
    const leaf = asText(baseLeaf);
    const book = leaf.workbookEvidence
      ? await readWorkbookEvidence(owner.registry, state, leaf.workbookEvidence, signal)
      : (leaf.raw as WorkbookIR | undefined);
    if (!book) fail('RESOURCE_NOT_FOUND', 'Workbook worksheet evidence is unavailable.');
    const effectiveSelection = book.selection ?? targetSelection ?? {};
    const alerts: ResourceAlert[] = [];
    const grid = workbookGrid(owner.config, state, book, route, alerts, effectiveSelection, undefined, content);
    const sheetInfo = grid.sheets[0];
    const spans = sheetInfo ? [{ unit: sheetInfo.index, startLine: sheetInfo.startLine, endLine: sheetInfo.endLine, label: sheetInfo.name }] : [];
    const resource: TextResource = {
      type: 'text',
      lines: grid.lines,
      blocks: grid.index.blocks,
      workbookSheets: grid.sheets,
      selection: `${leaf.selection ?? 'worksheet'} (${content})`,
      representation: leaf.representation,
      references: [],
      alerts,
      ...(spans.length ? { units: { kind: 'sheet', total: book.sheets.length, spans } } : {}),
      processedUnits: 1,
      totalUnits: book.sheets.length,
      raw: book,
    };
    return { state, resource };
  }

  // Whole-workbook hidden/ or all/ reading: ensure all worksheets (including hidden) are parsed.
  state = await ensureWorkbookSheets(owner, { ...bound, state }, signal);
  if (recalc && !state.resources[RECALCULATED_WORKBOOK + 'reading.txt']) {
    state = await recalculateResourceWorkbook(owner, { ...bound, state }, signal, RECALCULATED_WORKBOOK + 'reading.txt');
  }
  const names = state.workbook?.sheetNames ?? [];
  const mergedSheets: WorkbookIR['sheets'] = [];
  let templateBook: WorkbookIR | undefined;
  for (let i = 0; i < names.length; i++) {
    const idx = i + 1;
    const sheetRoute = worksheetReadingRoute(idx, undefined, basePrefix);
    if (recalc && !state.resources[sheetRoute] && !state.workbook?.chartSheets?.includes(idx)) {
      state = await recalculateResourceWorkbook(owner, { ...bound, state }, signal, sheetRoute);
    }
    const leaf = state.resources[sheetRoute] ?? state.resources[worksheetReadingRoute(idx)];
    if (leaf && leaf.type !== 'image' && asText(leaf).workbookEvidence) {
      const one = await readWorkbookEvidence(owner.registry, state, asText(leaf).workbookEvidence!, signal);
      templateBook ??= one;
      const found = one.sheets[i] ?? one.sheets.find(s => s.name === names[i]);
      if (found) {
        mergedSheets.push({ ...found, expanded: true });
        continue;
      }
    }
    mergedSheets.push({ name: names[i]!, order: idx, expanded: false });
  }
  const fullBook: WorkbookIR = {
    ...(templateBook ?? { sheets: mergedSheets }),
    sheets: mergedSheets,
    selection: undefined,
  };
  const alerts: ResourceAlert[] = [];
  const grid = workbookGrid(owner.config, state, fullBook, route, alerts, {}, undefined, content);
  const spans = grid.sheets.map(s => ({ unit: s.index, startLine: s.startLine, endLine: s.endLine, label: s.name }));
  const resource: TextResource = {
    type: 'text',
    lines: grid.lines,
    blocks: grid.index.blocks,
    workbookSheets: grid.sheets,
    selection: `${state.format.toUpperCase()} workbook (${content})`,
    representation: recalc ? 'recalculated-worksheet-cell-records-v1' : 'worksheet-cell-records-v1',
    references: [],
    alerts,
    ...(spans.length ? { units: { kind: 'sheet', total: mergedSheets.length, spans } } : {}),
    processedUnits: grid.sheets.length || 1,
    totalUnits: mergedSheets.length,
    raw: fullBook,
  };
  return { state, resource };
}

export async function ensureWorkbookInventory(owner: WorkbookSelectionResources, bound: BoundResource,

  signal?: AbortSignal): Promise<ResourceState> {
  const { state } = bound;
  if (state.workbook) return state;
  const { mount } = state;
  return owner.flights.run(mount + ':workbook-inventory', async sharedSignal => {
    const fresh = await owner.registry.load(mount, sharedSignal);
    if (fresh.workbook) return fresh;
    const { sheetNames } = await owner.service.workbookInventory(bound.source, fresh.format, fresh.source.sourceHash,
      fresh.recipe.backend ?? undefined, sharedSignal);
    return recordWorkbookInventory(owner, fresh, sheetNames, sharedSignal);
  }, signal);
}

export async function freezeWorkbook(owner: Pick<DocumentResources, 'registry'>, state: ResourceState, view: TextResource,
  signal?: AbortSignal) {
  const book = view.raw as WorkbookIR;
  const sheetNames = workbookNames(state, book);
  view.workbookEvidence = await storeWorkbookEvidence(owner.registry, state, book, signal);
  state.workbook ??= { sheetNames };
  delete view.raw;
}

function worksheetIndex(state: ResourceState, selection: Selection): number {
  return (state.workbook?.sheetNames.indexOf(selection.sheet!) ?? -1) + 1;
}

function selectionFromRoute(owner: WorkbookReadingResources, state: ResourceState, route: string) {
  const match = parseWorksheetRoute(route);
  if (match?.kind !== 'reading' && match?.kind !== 'sidecar') fail('RESOURCE_NOT_FOUND', 'The worksheet reading route does not exist.');
  const { prefix, selector, range, leaf } = match;
  const index = Number(selector);
  const name = state.workbook?.sheetNames[index - 1];
  if (!name) fail('RESOURCE_NOT_FOUND', 'The worksheet route is outside the frozen workbook inventory.');
  const selection = normalizeWorkbookSelection(owner, state, { sheet: name, range });
  return { prefix, selection, index, leaf };
}

function worksheetProjection(
  owner: WorkbookReadingResources, state: ResourceState, book: WorkbookIR, selection: Selection, route: string,
  alerts: ResourceAlert[], embeddedById?: ReadonlyMap<string, EmbeddedOfficeReference>,
): TextResource {
  const grid = workbookGrid(owner.config, state, book, route, alerts, selection, embeddedById);
  const sheet = grid.sheets[0];
  if (!sheet) fail('RESOURCE_NOT_FOUND', 'The selected workbook object has no worksheet reading.');
  const references = grid.embeddedLines.map(item => ({
    ...ref(item.uri, `Embedded ${item.format.toUpperCase()} document`, 'text'),
    inline: item.inline,
    lines: [lineRange(item.line)],
  }));
  return {
    type: 'text', lines: grid.lines, blocks: grid.index.blocks, workbookSheets: grid.sheets,
    ...(grid.unreadSheets.length ? { unreadSheets: grid.unreadSheets } : {}),
    selection: label(state.format, undefined, selection), coverage: grid.coverage,
    representation: (book.recalculation ? 'recalculated-' : '') + 'worksheet-cell-records-v1', references, alerts,
    units: { kind: 'sheet', total: book.sheets.length, spans: [
      { unit: sheet.index, label: sheet.name, startLine: sheet.startLine, endLine: sheet.endLine },
    ] }, processedUnits: 1, totalUnits: 1,
  };
}

function worksheetGridLeaf(reading: TextResource): TextResource {
  const sheet = reading.workbookSheets![0]!;
  const lines = reading.lines.slice(sheet.startLine - 1, sheet.endLine);
  const shift = 1 - sheet.startLine;
  const move = <T extends LineExtent>(extent: T): T => ({
    ...extent, startLine: extent.startLine + shift, endLine: extent.endLine + shift,
  });
  const facts = move({ ...sheet, rows: sheet.rows.map(item => ({ ...item, startLine: item.startLine + shift })),
    header: sheet.header && move(sheet.header) });
  return {
    type: 'text', lines, blocks: reading.blocks?.filter(item => item.startLine >= sheet.startLine
      && item.endLine <= sheet.endLine).map(move), workbookSheets: [facts],
    selection: reading.selection, representation: reading.representation, references: [], alerts: reading.alerts,
    units: { ...reading.units!, spans: reading.units!.spans.map(move) }, processedUnits: 1, totalUnits: 1,
  };
}

async function freezeWorksheet(owner: WorkbookReadingResources, state: ResourceState, book: WorkbookIR,
  selection: Selection, prefix: string, metadata?: ParseMetadata, signal?: AbortSignal,
  embeddedById?: ReadonlyMap<string, EmbeddedOfficeReference>, shared?: SharedSheetFiles) {
  const sheetNames = workbookNames(state, book);
  const index = sheetNames.indexOf(selection.sheet!) + 1;
  if (!index) fail('INVALID_ARGUMENT', 'Requested sheet does not exist. Use an exact name from the workbook inventory.');
  const directory = worksheetDirectory(index, selection.range, prefix);
  const route = directory + 'reading.txt';
  const alerts = metadata ? readingExtractionAlerts(metadata) : [];
  const reading = worksheetProjection(owner, state, book, selection, route, alerts, embeddedById);
  const evidence = { ...await storeWorkbookEvidence(owner.registry, state, { ...book, selection }, signal, shared), selection };
  const grid = worksheetGridLeaf(reading);
  reading.workbookEvidence = evidence;
  grid.workbookEvidence = { metadata: evidence.metadata, sheets: [evidence.sheets[index - 1]!], selection };
  state.workbook ??= { sheetNames };
  const diagnostics = {
    sheet: selection.sheet,
    ...(selection.range ? { range: selection.range } : {}),
    warnings: [...new Set([...(metadata?.warnings ?? []), ...reading.alerts.map(item => item.message)])],
  };
  reading.reportSections = { diagnostics, coverage: metadata?.coverage ?? reading.coverage };
  const meta = worksheetDirectory(index, selection.range, prefix + 'meta/');
  owner.registry.publish(state, route, reading);
  owner.registry.publish(state, directory + 'grid.txt', grid);
  owner.registry.publish(state, meta + 'ir.json', worksheetSidecar(reading, 'extracted-ir-v4', [], {
    workbookEvidence: { ...evidence, text: true },
  }));
  const compactMap = buildCompactSourceMap(READING_VERSION, reading.lines.length, reading.blocks);
  const mapArtifact = await owner.registry.putBytes(state, Buffer.from(compactMap.lines.join('\n') + '\n'), 'json');
  owner.registry.publish(state, meta + 'source-map.json', worksheetSidecar(reading, 'source-map-v5', [], {
    selection: 'reading source map snapshot', rawArtifact: mapArtifact, artifactText: mapArtifact,
  }));
}

function worksheetSidecar(reading: TextResource, representation: string, lines: string[], extra: Partial<TextResource>): TextResource {
  return { type: 'text', selection: reading.selection, representation, lines, references: [], alerts: [],
    processedUnits: 1, totalUnits: 1, ...extra };
}

function assertWorkbookReadingPolicy(owner: WorkbookReadingResources, state: ResourceState) {
  if (state.recipe.lineWidth !== owner.config.readMaxLineLength) {
    fail('RESOURCE_RECIPE_CHANGED', 'The frozen reading policy differs from this deployment. Read the native path to establish a new representation.');
  }
}

async function calculatedWorksheet(owner: WorkbookReadingResources, state: ResourceState, index: number, selection: Selection,
  signal?: AbortSignal) {
  const calculated = await readFrozenSheet(owner, state, RECALCULATED_WORKBOOK + 'reading.txt', index, signal);
  if (!calculated) return undefined;
  const original = state.resources[worksheetReadingRoute(index, selection.range)];
  owner.registry.verify(original);
  const evidence = asText(original).workbookEvidence!;
  const selected = await readWorkbookEvidence(owner.registry, state, evidence, signal);
  const sourceSheet = selected.sheets[index - 1]!;
  let sheet = { ...calculated.sheet, objects: sourceSheet.objects };
  if (selection.range) {
    const audit = workbookAudit(calculated.book, { selection, maxRangeCells: owner.config.maxRangeCells });
    sheet = { ...sourceSheet, objects: sourceSheet.objects,
      cells: mergeFrozenRangeCells(sourceSheet.cells ?? [], audit.sheets[0]!.cells) };
  }
  return { ...calculated.book, selection, sheets: selected.sheets.map((item, position) => position === index - 1 ? sheet : item) };
}

async function publishWorksheets(owner: WorkbookSelectionResources, bound: BoundResource,
  signal: AbortSignal, selection?: Selection) {
  const { state } = bound;
  const parsed = await owner.service.derive('parse', { ...bound.args, page: undefined, selection: selection ?? {},
    parserFingerprint: state.recipe.backend ?? undefined, signal }, { forPublication: true, ...(!selection && { allWorksheets: true }) });
  const { metadata, artifacts } = parsed;
  const book = takeWorkbookStructure(parsed);
  const names = workbookNames(state, book);
  const index = selection ? names.indexOf(selection.sheet!) + 1 : 0;
  if (selection && !index) fail('INVALID_ARGUMENT', 'Requested sheet does not exist. Use an exact name from the workbook inventory.');
  if (!selection && book.sheets.some(sheet => !sheet.expanded && sheet.type !== 'chartsheet')) {
    fail('WORKER_PROTOCOL', 'The workbook extraction did not include every worksheet.');
  }
  const embedded = await prepareEmbeddedOfficeReferences(owner, bound, parsed, signal);
  const embeddedById = embedded.length ? new Map(embedded.map(item => [item.sourceId, item])) : undefined;
  return owner.registry.locked(state.mount, async current => {
    if (current.parserFingerprint && current.parserFingerprint !== metadata.parserFingerprint) {
      fail('BACKEND_CHANGED', 'Parser identity changed; read the source again.');
    }
    current.parserFingerprint = metadata.parserFingerprint;
    current.workbook ??= { sheetNames: names };
    assertWorkbookNames(current, names);
    await publishWorkbookMediaImages(owner, current, artifacts, signal);
    if (selection) {
      if (!current.resources[worksheetReadingRoute(index, selection.range)]) {
        await freezeWorksheet(owner, current, book, selection, '', metadata, signal, embeddedById);
      }
    } else {
      current.workbook.chartSheets = book.sheets.flatMap((sheet, i) => sheet.type === 'chartsheet' ? [i + 1] : []);
      const shared: SharedSheetFiles = new WeakMap();
      const general = new Set(workbookWarnings(book));
      const common = (metadata.warnings ?? []).filter(warning => !general.has(warning));
      for (const scoped of worksheetSelections(book)) {
        const item = scoped.selection;
        if (current.resources[worksheetReadingRoute(names.indexOf(item.sheet) + 1)]) continue;
        const perSheet = { ...metadata, selection: item, warnings: [...workbookWarnings(scoped), ...common] };
        await freezeWorksheet(owner, current, scoped, item, '', perSheet, signal, embeddedById, shared);
      }
    }
    return { state: current, index };
  }, signal);
}

export async function ensureWorkbookSheets(owner: WorkbookSelectionResources, bound: BoundResource, signal?: AbortSignal) {
  const ready = (state: ResourceState) => state.workbook?.sheetNames.every((_, i) =>
    state.resources[worksheetReadingRoute(i + 1)] || state.workbook?.chartSheets?.includes(i + 1));
  if (ready(bound.state)) return bound.state;
  const { mount } = bound.state;
  return owner.flights.run(mount + ':workbook-all', async sharedSignal => {
    const state = await owner.registry.load(mount, sharedSignal);
    if (ready(state)) return state;
    assertWorkbookReadingPolicy(owner, state);
    return (await publishWorksheets(owner, { ...bound, state }, sharedSignal)).state;
  }, signal);
}

export async function ensureWorkbookSelection(owner: WorkbookSelectionResources, bound: BoundResource,
  selectionOrRoute: Selection | string, signal?: AbortSignal): Promise<{ state: ResourceState; route: string }> {
  const state = typeof selectionOrRoute === 'string' ? await ensureWorkbookInventory(owner, bound, signal) : bound.state;
  const requested = typeof selectionOrRoute === 'string' ? selectionFromRoute(owner, state, selectionOrRoute)
    : { prefix: '', selection: normalizeWorkbookSelection(owner, state, selectionOrRoute), index: 0, leaf: 'reading.txt' };
  const { selection, prefix, leaf } = requested;
  const index = requested.index || worksheetIndex(state, selection);
  const routeFor = (index: number, leaf: string) => worksheetDirectory(index, selection.range, leaf.endsWith('.json') ? prefix + 'meta/' : prefix) + leaf;
  const knownRoute = index ? routeFor(index, leaf) : undefined;
  if (knownRoute && state.resources[knownRoute]) return { state, route: knownRoute };
  const key = JSON.stringify([selection.sheet, selection.range, prefix]);
  const mount = state.mount;
  return owner.flights.run(mount + ':workbook-selection:' + key, async sharedSignal => {
    const fresh = await owner.registry.load(mount, sharedSignal);
    const existingIndex = index || worksheetIndex(fresh, selection);
    const existingRoute = existingIndex ? routeFor(existingIndex, 'reading.txt') : undefined;
    if (existingRoute && fresh.resources[existingRoute]) return { state: fresh, index: existingIndex };
    assertWorkbookReadingPolicy(owner, fresh);
    if (!prefix) return publishWorksheets(owner, { ...bound, state: fresh }, sharedSignal, selection);
    if (!fresh.resources[RECALCULATED_WORKBOOK + 'reading.txt']) {
      fail('RESOURCE_NOT_FOUND', 'Read the recalculated worksheet URI to establish its reading.');
    }
    const original = await ensureWorkbookSelection(owner, { ...bound, state: fresh }, selection, sharedSignal);
    const book = await calculatedWorksheet(owner, original.state, existingIndex, selection, sharedSignal);
    if (!book) fail('RESOURCE_NOT_FOUND', 'Read the recalculated worksheet URI to establish its reading.');
    return owner.registry.locked(mount, async current => {
      if (!current.resources[routeFor(existingIndex, 'reading.txt')]) {
        await freezeWorksheet(owner, current, book, selection, prefix, undefined, sharedSignal);
      }
      return { state: current, index: existingIndex };
    }, sharedSignal);
  }, signal).then(result => ({ state: result.state, route: routeFor(result.index, leaf) }));
}

export async function ensureWorkbookDetail(owner: WorkbookSelectionResources, bound: BoundResource, route: string,
  signal?: AbortSignal): Promise<ResourceState> {
  if (!followsWorkbookAlias(bound) || (!bound.refreshed && bound.state.workbook)) return bound.state;
  const state = await ensureWorkbookInventory(owner, bound, signal);
  const request = detailSelection(owner, state, route);
  if (await frozenDetail(owner, state, request, signal)) return state;
  if (request.prefix && await frozenDetail(owner, state, { ...request, prefix: '' }, signal)) return state;
  return (await ensureWorkbookSelection(owner, { ...bound, state }, request.selection, signal)).state;
}

async function recalculationBase(owner: WorkbookRecalculationResources, bound: BoundResource, route: string,
  signal?: AbortSignal): Promise<{ state: ResourceState; route?: string }> {
  if (route === 'reading.txt' || route === 'index.txt' || route === 'issues.txt'
    || route === 'meta/source-map.json' || route === 'meta/ir.json'
    || workbookAuditRoute.test(route)) {
    if (bound.state.resources[RECALCULATED_WORKBOOK + 'reading.txt']) return { state: bound.state };
    return { state: await owner.ensureUnit(bound, signal), route: 'reading.txt' };
  }
  if (parseWorksheetRoute(route)?.kind === 'detail') {
    const request = detailSelection(owner, bound.state, route);
    const ready = await frozenDetail(owner, bound.state, { ...request, prefix: RECALCULATED_WORKBOOK }, signal);
    if (ready) return { state: bound.state };
    const base = await frozenDetail(owner, bound.state, request, signal);
    if (!base) fail('RESOURCE_NOT_FOUND', 'Establish the worksheet or range reading before requesting recalculation.');
    return { state: bound.state, route: base.route };
  }
  const state = await ensureWorkbookInventory(owner, bound, signal);
  const request = selectionFromRoute(owner, state, route);
  const calculatedRoute = worksheetReadingRoute(request.index, request.selection.range, RECALCULATED_WORKBOOK);
  if (state.resources[calculatedRoute]) return { state };
  return ensureWorkbookSelection(owner, { ...bound, state }, worksheetReadingRoute(request.index, request.selection.range), signal);
}

function assertFormulas(book: WorkbookIR) {
  if (!book.sheets.some(sheet => sheet.cells?.some(cell => cell.kind === 'formula'))) {
    fail('INVALID_ARGUMENT', 'The selected workbook resource contains no formulas.');
  }
}

async function publishRecalculation(owner: WorkbookRecalculationResources, bound: BoundResource, current: ResourceState,
  baseRoute: string, target: string, signal: AbortSignal) {
  if (baseRoute === 'reading.txt') {
    const leaf = current.resources[baseRoute];
    owner.registry.verify(leaf);
    const original = await readWorkbookEvidence(owner.registry, current, asText(leaf).workbookEvidence!, signal);
    assertFormulas(original);
    const calculated = await recalculateWorkbook(owner.service, bound.source, undefined, signal, current.format as WorkbookFormat);
    const raw = mergeRecalculatedWorkbook(original, calculated.raw, calculated.metadata);
    const parsed: DerivedArtifact = { metadata: { format: current.format, warnings: [], coverage: {} }, artifacts: { 'document.json': jsonBytes(raw) } };
    const { view, resources } = owner.project(current, parsed, [], RECALCULATED_WORKBOOK);
    view.reportSections = { diagnostics: { recalculated: true, warnings: view.alerts.map(a => a.message) } };
    await freezeWorkbook(owner, current, view, signal);
    for (const [route, resource] of resources) owner.registry.publish(current, route, resource);
    owner.registry.publish(current, target, view);
    const uri = (r: string) => owner.registry.uri(current.mount, r);
    owner.registry.publish(current, `${RECALCULATED_WORKBOOK}index.txt`, buildWorkbookIndex(
      current.format, raw, view.workbookSheets, view.lines.length, uri, RECALCULATED_WORKBOOK, false, Number.MAX_SAFE_INTEGER,
    ));
    const issues = buildIssuesLedger(view.alerts, RECALCULATED_WORKBOOK, view.unreadSheets);
    owner.registry.publish(current, `${RECALCULATED_WORKBOOK}issues.txt`, worksheetSidecar(view, 'issues-v5', issues.lines, {
      selection: 'recalculated workbook issues',
    }));
    const compactMap = buildCompactSourceMap(READING_VERSION, view.lines.length, view.blocks);
    const mapArtifact = await owner.registry.putBytes(current, Buffer.from(compactMap.lines.join('\n') + '\n'), 'json');
    owner.registry.publish(current, `${RECALCULATED_WORKBOOK}meta/source-map.json`, worksheetSidecar(view, 'source-map-v5', [], {
      selection: 'recalculated source map', rawArtifact: mapArtifact, artifactText: mapArtifact,
    }));
    if (view.workbookEvidence) {
      owner.registry.publish(current, `${RECALCULATED_WORKBOOK}meta/ir.json`, worksheetSidecar(view, 'extracted-ir-v4', [], {
        workbookEvidence: { ...view.workbookEvidence, text: true },
      }));
    }
    return;
  }
  const { index, selection } = selectionFromRoute(owner, current, baseRoute);
  const rootResult = await calculatedWorksheet(owner, current, index, selection, signal);
  if (rootResult) {
    await freezeWorksheet(owner, current, rootResult, selection, RECALCULATED_WORKBOOK, undefined, signal);
    return;
  }
  const stored = current.resources[baseRoute];
  owner.registry.verify(stored);
  const evidence = asText(stored).workbookEvidence;
  if (!evidence) fail('RESOURCE_NOT_FOUND', 'The worksheet reading has no frozen source evidence.');
  const original = await readWorkbookEvidence(owner.registry, current, evidence, signal);
  assertFormulas(original);
  const calculated = await recalculateWorkbook(owner.service, bound.source, selection, signal, current.format as WorkbookFormat);
  workbookNames(current, calculated.raw);
  const merged = mergeRecalculatedWorkbook(original, calculated.raw, calculated.metadata);
  await freezeWorksheet(owner, current, merged, selection, RECALCULATED_WORKBOOK, undefined, signal);
}

export async function recalculateResourceWorkbook(owner: WorkbookRecalculationResources, bound: BoundResource,
  signal?: AbortSignal, route = 'reading.txt'): Promise<ResourceState> {
  const base = await recalculationBase(owner, bound, route.replace(/^recalculated\//u, ''), signal);
  if (!base.route) return base.state;
  const mount = base.state.mount;
  const baseRoute = base.route;
  const target = RECALCULATED_WORKBOOK + baseRoute;
  if (base.state.resources[target]) return base.state;
  return owner.flights.run(mount + ':recalculate:' + baseRoute, async sharedSignal =>
    owner.registry.locked(mount, async current => {
      if (!current.resources[target]) await publishRecalculation(owner, bound, current, baseRoute, target, sharedSignal);
      return current;
    }, sharedSignal), signal);
}
