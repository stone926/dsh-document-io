import { createHash } from 'node:crypto';
import { chooseEmbeddedSemanticName, detectEmbeddedDocumentPayload, isStandaloneBiffChart } from '../office/embedded-document-payload.js';
import { EMBEDDED_OFFICE_DIRECTORY, isEmbeddedOfficePlacement, type EmbeddedOfficePlacement } from '../office/embedded-office-artifacts.js';
import { DocumentError, isSourceFailure, memoryFailure } from '../errors.js';
import { detectEbookFormat } from '../ebook/ebook-format.js';
import { parseRange } from '../grid.js';
import { unselectedWorksheet, workbookWarnings } from './xlsx-projections.js';
import type { Selection, WorkbookIR, WorksheetIR, WorksheetObject } from '../grid-types.js';
import type { XlsxRelationship } from './xlsx-opc.js';
import { normalizeSelection } from '../selection.js';
import type { DocumentConfig } from '../service-types.js';
import type { WorkerResult } from '../worker-types.js';
import { DEFAULT_CONFIG } from '../config.js';
import { boundedWorkbookLimit, WorkbookBudget, xlsxCorrupt, xlsxTooLarge } from './xlsx-budget.js';
import { relationshipPart } from '../opc-paths.js';
import { CONTENT_TYPES, identifyOfficePackage, readOfficeXml, readRelationships, relatedPart, relationshipId, relationshipKind } from './xlsx-opc.js';
import type { OfficeZipFormat } from './xlsx-opc.js';
import { COMMENT_PERSON_REL, readCommentAuthors, readWorksheetComments } from './xlsx-comments.js';
import type { SharedStringEntry } from './xlsx-cell.js';
import { resolveAreas } from './xlsx-areas.js';
import type { WorksheetProbe } from '../view/worksheet-reference.js';
import { parseWorksheet } from './xlsx-sheet.js';
import { readWorksheetDrawingText, verifyLegacyCommentDrawings } from './xlsx-drawings.js';
import { collectWorkbookMediaImages, readWorkbookRichImages, WorksheetFigures, type WorkbookMediaImageEntry } from './xlsx-rich-images.js';
import { createWorkbookFormulaResolver } from '../office/ooxml-charts.js';
import { readFilterControls } from './xlsx-filter-controls.js';
import { readWorksheetPivotTables, readWorksheetTables } from './xlsx-structured-metadata.js';
import { readWorkbookStyles, readWorkbookThemeColors } from './xlsx-styles.js';
import { attr, attributeRecord, decodeSpreadsheetText, isSpreadsheetNamespace, SpreadsheetRichText } from './xlsx-xml.js';
import { hasZipSignature, XlsxZip } from './xlsx-zip.js';
import { revealWorksheet } from './worksheet-reveal.js';

type DateSystem = '1900' | '1904';
type Origin = 'source-file' | 'normalized-file';
type SheetKind = 'worksheet' | 'chartsheet';
interface SheetPart { sheetId?: string; name: string; order: number; type: SheetKind; state: string; part: string }
type SheetRecord = Omit<SheetPart, 'part'> & WorksheetIR & { coverage: string };

export async function detectZipDocument(bytes: Buffer, config: DocumentConfig, signal?: AbortSignal,
  onMainPartSize?: (bytes: number) => void): Promise<OfficeZipFormat | 'epub' | undefined> {
  if (!hasZipSignature(bytes)) return undefined;
  if (detectEbookFormat(bytes, config) === 'epub') return 'epub';
  const archive = await XlsxZip.open(bytes, config, signal, true);
  const identified = await identifyOfficePackage(archive, new WorkbookBudget(config, signal, true), signal);
  const size = identified && archive.size(identified.part);
  if (size !== undefined) onMainPartSize?.(size);
  return identified?.format;
}

async function openWorkbook(bytes: Buffer, config: DocumentConfig, budget: WorkbookBudget, signal?: AbortSignal) {
  const mismatch = () => new DocumentError('DOCUMENT_TYPE_MISMATCH', 'Source does not identify an XLSX workbook.', { stage: 'inspect', backend: 'workbook' });
  if (!hasZipSignature(bytes)) throw mismatch();
  const archive = await XlsxZip.open(bytes, config, signal);
  const identified = await identifyOfficePackage(archive, budget, signal);
  if (identified?.format !== 'xlsx') throw mismatch();
  const mainPart = identified.part;
  const relations = await readRelationships(archive, mainPart, budget, signal);
  const filterCaches = new Set<string>();
  const sheets: SheetPart[] = [], definedNames: Record<string, string>[] = [];
  const sheetNames = new Set<string>(), sheetParts = new Set<string>();
  let calculationSettings: Record<string, string> = {}, dateSystem: DateSystem = '1900';
  let name: Record<string, string> | undefined, expression: string[] = [], expressionChars = 0;
  const path: string[] = [];
  await readOfficeXml(archive, mainPart, budget, {
    open(tag) {
      budget.add('objects');
      const local = isSpreadsheetNamespace(tag.uri) ? tag.local : '';
      const parent = path.at(-1);
      path.push(local);
      if ((tag.local === 'slicerCache' || tag.local === 'timelineCacheRef') && parent === '') {
        const id = relationshipId(tag);
        if (id) filterCaches.add(id);
      }
      if (path.length === 1 && local !== 'workbook') xlsxCorrupt('Workbook main part has an invalid root element.');
      if (path.length === 2 && local === 'workbookPr') {
        if (['true', '1'].includes(attr(tag, 'date1904') ?? '')) dateSystem = '1904';
      } else if (path.length === 2 && local === 'calcPr') {
        calculationSettings = attributeRecord(tag);
        budget.add('artifactBytes', Buffer.byteLength(JSON.stringify(calculationSettings)));
      } else if (path.length === 3 && parent === 'definedNames' && local === 'definedName') {
        name = attributeRecord(tag);
        expression = [];
        expressionChars = 0;
      } else if (path.length === 3 && parent === 'sheets' && local === 'sheet') {
        const title = decodeSpreadsheetText(attr(tag, 'name') ?? ''), state = attr(tag, 'state') ?? 'visible';
        const relation = relations.get(relationshipId(tag) ?? '');
        const kind = relation && relationshipKind(relation);
        if (!relation?.part || (kind !== 'worksheet' && kind !== 'chartsheet') || !archive.has(relation.part)) {
          return xlsxCorrupt('Workbook has a missing, external or unsupported sheet relationship.');
        }
        const titleKey = title.toUpperCase(), partKey = relation.part.toLowerCase();
        if (!title || sheetNames.has(titleKey) || sheetParts.has(partKey) || !['visible', 'hidden', 'veryHidden'].includes(state)) {
          return xlsxCorrupt('Workbook has invalid or duplicate sheet metadata.');
        }
        if (sheets.length >= budget.maxSheets) xlsxTooLarge('Workbook has too many sheets.');
        sheetNames.add(titleKey);
        sheetParts.add(partKey);
        sheets.push({ name: title, state, ...(attr(tag, 'sheetId') && { sheetId: attr(tag, 'sheetId') }), order: sheets.length + 1, type: kind, part: relation.part });
        budget.add('artifactBytes', Buffer.byteLength(JSON.stringify(title)));
      }
    },
    text(value) {
      if (name && path.length === 3) {
        expressionChars += value.length;
        if (expressionChars > budget.remaining('artifactBytes')) xlsxTooLarge('Workbook defined names exceed their byte budget.');
        expression.push(value);
      }
    },
    close() {
      if (name && path.length === 3) {
        name.expression = expression.join('');
        budget.add('artifactBytes', Buffer.byteLength(JSON.stringify(name)) + 1);
        definedNames.push(name);
        name = undefined;
        expression = [];
      }
      path.pop();
    },
  }, signal);
  if (!sheets.length) xlsxCorrupt('Workbook does not list any sheets.');
  return { archive, mainPart, declaresXml: identified.declaresXml, relations, filterCaches, sheets, definedNames, calculationSettings, dateSystem };
}

async function readSharedStrings(archive: XlsxZip, part: string | undefined, budget: WorkbookBudget, signal?: AbortSignal): Promise<SharedStringEntry[]> {
  if (!part) return [];
  const strings: SharedStringEntry[] = [];
  let depth = 0, recordNodes = 0, rich: SpreadsheetRichText | undefined;
  await readOfficeXml(archive, part, budget, {
    open(tag) {
      if (++depth === 1 && (!isSpreadsheetNamespace(tag.uri) || tag.local !== 'sst')) xlsxCorrupt('Workbook shared strings part has an invalid root element.');
      if (depth === 2 && isSpreadsheetNamespace(tag.uri) && tag.local === 'si') {
        budget.add('sharedStrings');
        rich = new SpreadsheetRichText(budget.maxTextChars, budget.remaining('sharedStringBytes'),
          'Shared strings exceed their byte budget.');
        recordNodes = 1;
      } else if (rich) {
        if (++recordNodes > budget.maxObjects) xlsxTooLarge('Shared string XML nodes exceed their per-record object budget.');
        rich.open(tag);
      } else {
        budget.add('objects');
      }
    },
    close(tag) {
      if (depth === 2 && rich) {
        const { value, bytes, runs } = rich.finish();
        budget.add('sharedStringBytes', bytes);
        strings.push(runs ? { value, runs } : value);
        rich = undefined;
      } else if (depth > 2) rich?.close(tag);
      depth--;
    },
    text(value) { rich?.text(value); },
  }, signal);
  return strings;
}

async function validateWorkbookArchive(book: Awaited<ReturnType<typeof openWorkbook>>, budget: WorkbookBudget, signal?: AbortSignal) {
  const { archive, mainPart, declaresXml, relations, sheets } = book;
  const sheetXml = new Set(sheets.map(sheet => archive.physicalName(sheet.part)));
  for (const kind of ['sharedStrings', 'styles', COMMENT_PERSON_REL]) {
    const part = relatedPart(archive, relations, kind);
    if (part) sheetXml.add(archive.physicalName(part));
  }
  const visited = new Set([CONTENT_TYPES, relationshipPart(''), mainPart, relationshipPart(mainPart)].map(name => archive.physicalName(name)));
  for (const part of archive.physicalNames) {
    budget.check();
    if (visited.has(part)) continue;
    if (sheetXml.has(part) || declaresXml(part) || /\.(?:xml|rels)$/i.test(part)) await readOfficeXml(archive, part, budget, {}, signal);
    else for await (const _chunk of archive.read(part, Infinity)) budget.check();
  }
}

function selectedWorksheet(sheets: SheetPart[], name?: string) {
  const sheet = sheets.find(sheet => sheet.name === name);
  return { sheet, worksheet: sheet ? { name: sheet.name, order: sheet.order, state: sheet.state, type: sheet.type } : null };
}

export async function inspectXlsxInventory(bytes: Buffer, config: DocumentConfig, probe?: WorksheetProbe, signal?: AbortSignal) {
  const budget = new WorkbookBudget(config, signal);
  const { archive, sheets, relations, dateSystem } = await openWorkbook(bytes, config, budget, signal);
  const sheetNames = sheets.map(sheet => sheet.name);
  if (!probe) return { sheetNames };
  const persons = probe.references.some(ref => ref.axis)
    ? await readCommentAuthors(archive, relatedPart(archive, relations, COMMENT_PERSON_REL), budget, signal) : new Map<string, string>();
  const selections = await resolveAreas(sheets, probe, async ({ name, part }, measure) => {
    const relationships = await readRelationships(archive, part, budget, signal);
    const comments = await readWorksheetComments(archive, relationships, persons, undefined, budget, signal);
    for (const address of comments.keys()) measure(parseRange(address));
    const { objects = [] } = await parseWorksheet({
      xml: archive.read(part, budget.remaining('xmlBytes')), name, sharedStrings: [], numberFormats: [],
      dateSystem, origin: 'source-file', relationships, budget, signal, measure,
    });
    await readWorksheetDrawingText(archive, relationships, objects, undefined, budget, signal);
    for (const { drawing } of objects) {
      if (!drawing) continue;
      for (const shapes of [drawing.textShapes, drawing.pictures, drawing.charts, drawing.diagrams]) {
        for (const shape of shapes ?? []) if (shape.range) measure(parseRange(shape.range));
      }
    }
  }, config.maxRangeCells);
  return { sheetNames, selections };
}

export async function inspectXlsx(bytes: Buffer, config: DocumentConfig, signal?: AbortSignal, sheetName?: string): Promise<WorkerResult> {
  const budget = new WorkbookBudget(config, signal);
  const book = await openWorkbook(bytes, config, budget, signal);
  await validateWorkbookArchive(book, budget, signal);
  return { format: 'xlsx', pageCount: null, slideCount: null, hiddenSlides: [], locationKind: 'worksheet-cell', warnings: [],
    ...(sheetName !== undefined ? { worksheet: selectedWorksheet(book.sheets, sheetName).worksheet } : {}) };
}

export async function prepareXlsxRange(bytes: Buffer, config: DocumentConfig, selection: Selection = {}, signal?: AbortSignal) {
  const chosen = normalizeSelection('xlsx', selection, config);
  if (!chosen?.sheet) throw new DocumentError('INVALID_ARGS', 'Workbook image preparation requires an exact worksheet name.');
  const budget = new WorkbookBudget(config, signal);
  const book = await openWorkbook(bytes, config, budget, signal);
  await validateWorkbookArchive(book, budget, signal);
  const { sheet, worksheet } = selectedWorksheet(book.sheets, chosen.sheet);
  const metadata = { format: 'xlsx', worksheet, warnings: [] };
  if (sheet?.type !== 'worksheet') return { metadata };
  const { replacements, preparation } = await revealWorksheet(book.archive, book.mainPart, sheet, chosen.range, config, signal);
  const prepared = replacements.size ? await book.archive.replace(replacements, config, signal) : undefined;
  return { metadata: { ...metadata, worksheetRenderPreparation: preparation }, prepared };
}

async function readWorksheetEmbeddedDocuments(
  archive: XlsxZip,
  sheetPart: string,
  sheetIndex: number,
  relationships: ReadonlyMap<string, XlsxRelationship>,
  objects: WorksheetObject[],
  config: DocumentConfig,
  budget: WorkbookBudget,
  embeddedDocuments: EmbeddedOfficePlacement[],
  embeddedFiles: Map<string, Buffer>,
  signal?: AbortSignal,
): Promise<void> {
  let ordinal = 0;
  let embeddedBytes = 0;
  const maxEmbeddedBytes = Math.min(config.maxArtifactBytes, config.maxUncompressedBytes);
  const maxInputBytes = Math.min(config.maxInputBytes, config.maxArtifactBytes);
  for (const obj of objects) {
    if (obj.type !== 'oleObject' || !obj.relationship) continue;
    const rel = relationships.get(obj.relationship);
    const relKind = rel ? relationshipKind(rel) : undefined;
    if (!rel || rel.external || (relKind !== 'oleObject' && relKind !== 'package') || !rel.part) continue;
    const target = archive.physicalName(rel.part);
    if (!target) continue;
    const size = archive.size(target);
    if (size === undefined || size <= 0 || size > maxInputBytes || embeddedBytes + size > maxEmbeddedBytes) continue;
    budget.check();
    let raw: Buffer;
    try {
      raw = archive.readSync(target, maxInputBytes);
    } catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      if (error instanceof DocumentError && isSourceFailure(error.code, error.reason)) continue;
      throw error;
    }
    let detected: Awaited<ReturnType<typeof detectEmbeddedDocumentPayload>>;
    try {
      detected = await detectEmbeddedDocumentPayload(raw, { ...config, maxInputBytes }, signal);
    } catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
      if (error instanceof DocumentError && isSourceFailure(error.code, error.reason)) continue;
      throw error;
    }
    if (!detected || isStandaloneBiffChart(detected) || !detected.format) continue;
    const sha256 = createHash('sha256').update(detected.data).digest('hex');
    const packageSha256 = detected.wrapper ? createHash('sha256').update(raw).digest('hex') : sha256;
    const file = `${EMBEDDED_OFFICE_DIRECTORY}/${sha256}.${detected.format}`;
    const sourceId = `${sheetPart}:oleObject:${ordinal}`;
    const sourceObject = `${sheetPart}#oleObject-${ordinal}`;
    ordinal += 1;
    const semanticName = chooseEmbeddedSemanticName({
      format: detected.format,
      digest: sha256,
      originalFilename: detected.originalFilename,
      documentTitle: detected.documentTitle,
      hostTitle: obj.name,
      sheetNames: detected.sheetNames,
    });
    const placement: EmbeddedOfficePlacement = {
      page: sheetIndex,
      sourceId,
      sourceObject,
      relationshipId: obj.relationship,
      relatedPart: target,
      format: detected.format,
      packageBytes: size,
      packageSha256,
      sha256,
      bytes: detected.data.length,
      file,
      ...(detected.wrapper ? { wrapper: detected.wrapper } : {}),
      ...(detected.originalFilename ? { originalFilename: detected.originalFilename } : {}),
      ...(detected.documentTitle ? { documentTitle: detected.documentTitle } : {}),
      ...(obj.name ? { hostTitle: obj.name } : {}),
      semanticName,
      ...(detected.sheetNames?.length ? { sheetNames: detected.sheetNames } : {}),
    };
    if (!isEmbeddedOfficePlacement(placement, maxInputBytes)) continue;
    const fresh = !embeddedFiles.has(file);
    if (fresh) {
      if (embeddedBytes + detected.data.length > maxEmbeddedBytes) continue;
      embeddedBytes += detected.data.length;
      embeddedFiles.set(file, detected.data);
    }
    embeddedDocuments.push(placement);
    obj.coverage = 'embedded-document';
    obj.embeddedDocument = {
      sourceId,
      format: detected.format,
      relatedPart: target,
      semanticName,
      ...(detected.originalFilename ? { originalFilename: detected.originalFilename } : {}),
      ...(detected.documentTitle ? { documentTitle: detected.documentTitle } : {}),
      ...(detected.sheetNames?.length ? { sheetNames: detected.sheetNames } : {}),
    };
  }
}

export async function readXlsxWorkbook(bytes: Buffer, config: DocumentConfig, selection?: Selection,
  valueOrigin: Origin = 'source-file', signal?: AbortSignal, allWorksheets = false): Promise<{
    book: WorkbookIR;
    warnings: string[];
    maxCellJsonBytes: number;
    embeddedDocuments: EmbeddedOfficePlacement[];
    embeddedFiles: Map<string, Buffer>;
    mediaImages: WorkbookMediaImageEntry[];
    mediaImageFiles: Map<string, Buffer>;
  }> {
  if (valueOrigin !== 'source-file' && valueOrigin !== 'normalized-file') {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Workbook value origin must describe a source or normalized file.', {
      stage: 'parse-workbook', reason: 'origin-invalid', backend: 'workbook',
    });
  }
  const budget = new WorkbookBudget(config, signal);
  const maxRangeCells = boundedWorkbookLimit(config.maxRangeCells, DEFAULT_CONFIG.maxRangeCells);
  const chosen = normalizeSelection('xlsx', selection, { maxRangeCells }) ?? {};
  const range = chosen.range ? parseRange(chosen.range) : undefined;
  const { archive, relations, filterCaches, sheets, dateSystem, calculationSettings, definedNames } = await openWorkbook(bytes, config, budget, signal);
  if (chosen.sheet !== undefined && !sheets.some(sheet => sheet.name === chosen.sheet)) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Requested sheet does not exist. Use an exact name from the workbook inventory.', {
      stage: 'parse-workbook', reason: 'sheet-not-found', backend: 'workbook',
    });
  }
  const sharedStrings = await readSharedStrings(archive, relatedPart(archive, relations, 'sharedStrings'), budget, signal);
  const themeColors = await readWorkbookThemeColors(archive, relatedPart(archive, relations, 'theme'), budget, signal);
  const { numberFormats, fontNames, fillColors } = await readWorkbookStyles(archive, relatedPart(archive, relations, 'styles'), budget, signal, themeColors);
  const persons = await readCommentAuthors(archive, relatedPart(archive, relations, COMMENT_PERSON_REL), budget, signal);
  const richImages = await readWorkbookRichImages(archive, relations, budget, signal);
  const records: SheetRecord[] = [];
  const figures = sheets.map(() => new WorksheetFigures());
  const expandedMeta: {
    record: SheetRecord;
    part: string;
    sheetIndex: number;
    relationships: Map<string, XlsxRelationship>;
    commentAddresses: Set<string>;
  }[] = [];
  const embeddedDocuments: EmbeddedOfficePlacement[] = [];
  const embeddedFiles = new Map<string, Buffer>();
  for (const [sheetOffset, { part, ...sheet }] of sheets.entries()) {
    budget.check();
    const expanded = chosen.sheet === undefined ? allWorksheets || sheet.state === 'visible' : chosen.sheet === sheet.name;
    if (!expanded) {
      records.push(unselectedWorksheet(sheet));
      continue;
    }
    const relationships = await readRelationships(archive, part, budget, signal);
    if (sheet.type === 'chartsheet') {
      if (range) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Chart sheets have no cell ranges.', {
        stage: 'parse-workbook', reason: 'invalid-range', backend: 'workbook',
      });
      const objects: WorksheetObject[] = [];
      let depth = 0;
      await readOfficeXml(archive, part, budget, {
        open(tag) {
          if (++depth === 1 && (!isSpreadsheetNamespace(tag.uri) || tag.local !== 'chartsheet')) xlsxCorrupt('Invalid chart sheet root.');
          if (depth === 2 && isSpreadsheetNamespace(tag.uri) && tag.local === 'drawing') {
            const id = relationshipId(tag);
            const rel = id && relationships.get(id);
            if (rel && !rel.external && relationshipKind(rel) === 'drawing' && rel.part && archive.has(rel.part)) {
              objects.push({ type: 'drawing', relationship: rel.id, coverage: 'not-interpreted' });
              budget.add('objects', 1);
            }
          }
        },
        close() { depth--; },
      }, signal);
      if (!objects.length) records.push({ ...unselectedWorksheet(sheet), coverage: 'chartsheet-unresolved' });
      else {
        const record: SheetRecord = { ...sheet, expanded, sourceChartSheet: true, coverage: 'chartsheet-drawings', objects };
        records.push(record);
        expandedMeta.push({ record, part, sheetIndex: sheetOffset + 1, relationships, commentAddresses: new Set() });
      }
      continue;
    }
    const comments = await readWorksheetComments(archive, relationships, persons, chosen.range, budget, signal);
    const commentAddresses = new Set<string>();
    for (const [address, annotations] of comments) {
      if (annotations.some(annotation => annotation.kind === 'note')) commentAddresses.add(address);
    }
    const parsed = await parseWorksheet({ xml: archive.read(part, budget.remaining('xmlBytes')),
      name: sheet.name, selection: chosen, sharedStrings, numberFormats, fontNames, fillColors, dateSystem, origin: valueOrigin,
      relationships, comments, richImages, figures: figures[sheetOffset], budget, signal });
    const record: SheetRecord = { ...sheet, expanded, coverage: 'stored-cell-records', ...parsed };
    if (record.objects?.length) {
      const tables = await readWorksheetTables(archive, relationships, record.objects, budget);
      if (tables.length) record.tables = tables;
      const pivotTables = await readWorksheetPivotTables(archive, relationships, record.objects, budget, undefined, signal);
      if (pivotTables.length) record.pivotTables = pivotTables;
    }
    records.push(record);
    expandedMeta.push({ record, part, sheetIndex: sheetOffset + 1, relationships, commentAddresses });
  }
  await readFilterControls(archive, budget, relations, filterCaches, expandedMeta);
  const lookupSheets = records
    .filter(s => s.expanded && Array.isArray(s.cells))
    .map(s => ({ name: s.name, cells: s.cells }));
  for (const { record, part, sheetIndex, relationships, commentAddresses } of expandedMeta) {
    if (!record.objects?.length) continue;
    // A batch produces the same per-sheet evidence as separate selections.
    const scope = allWorksheets ? [record] : lookupSheets;
    const resolveFormula = scope.length ? createWorkbookFormulaResolver(scope, record.name) : undefined;
    await readWorksheetDrawingText(archive, relationships, record.objects, range, budget, signal, {
      figures: figures[sheetIndex - 1],
      chart: {
        maxChartCells: maxRangeCells,
        date1904: String(dateSystem) === '1904',
        resolveFormula,
      },
      diagram: {
        maxDepth: config.maxNestingDepth,
      },
    });
    await verifyLegacyCommentDrawings(archive, relationships, record.objects, commentAddresses, range, budget, signal);
    await readWorksheetEmbeddedDocuments(
      archive, part, sheetIndex, relationships, record.objects, config, budget, embeddedDocuments, embeddedFiles, signal,
    );
  }
  const { images: mediaImages, files: mediaImageFiles } = await collectWorkbookMediaImages(archive, records, config, figures, signal);
  const source = valueOrigin === 'source-file';
  const book = {
    format: 'xlsx', selection: chosen, dateSystem, calculationSettings, definedNames,
    formulaPolicy: source ? 'stored expressions and cached results; no evaluation or recalculation'
      : 'stored expressions and cached results of normalized artifact; no explicit recalculation request; import/export may change caches',
    valueOrigin, sheets: records,
    coverage: {
      cells: 'selected-stored-records-and-comment-anchors', missingCells: 'implicit-blank-unless-annotated',
      formulaExpansion: 'shared-formula-expressions-expanded-for-selected-cells; arrays-and-data-tables-not-expanded',
      cacheFreshness: 'unverified', displayFormatting: 'raw-values-plus-format; not-Excel-display-text',
      hyperlinks: 'saved-targets-and-locations; not-followed', comments: 'cell-notes-and-threaded-messages',
      phoneticGuides: 'not-interpreted; excluded-from-primary-values',
      charts: 'series, axes and drawing anchors', images: 'saved image resources and anchors',
      pivots: 'stored results and saved field/filter configuration; cache freshness unverified',
    },
  };
  const warnings = workbookWarnings(book);
  return { book, warnings, maxCellJsonBytes: budget.maxCellJsonBytes, embeddedDocuments, embeddedFiles, mediaImages, mediaImageFiles };
}
