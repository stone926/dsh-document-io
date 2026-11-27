import { DocumentError } from './errors.js';
import { detectEbookFormat } from './ebook-format.js';
import type { Selection, WorkbookIR, WorksheetIR } from './grid-types.js';
import { normalizeSelection } from './selection.js';
import type { DocumentConfig } from './service-types.js';
import type { WorkerResult } from './worker-types.js';
import { boundedWorkbookLimit, WorkbookBudget, xlsxCorrupt, xlsxTooLarge } from './xlsx-budget.js';
import { relationshipPart } from './opc-paths.js';
import { CONTENT_TYPES, identifyOfficePackage, readOfficeXml, readRelationships, relationshipId, relationshipKind } from './xlsx-opc.js';
import type { OfficeZipFormat, XlsxRelationship } from './xlsx-opc.js';
import { parseWorksheet } from './xlsx-sheet.js';
import { readNumberFormats } from './xlsx-styles.js';
import { attr, attributeRecord, decodeSpreadsheetText, isSpreadsheetNamespace, SpreadsheetRichText } from './xlsx-xml.js';
import { hasZipSignature, XlsxZip } from './xlsx-zip.js';
import { revealWorksheet } from './worksheet-reveal.js';

export const XLSX_PARSER_FINGERPRINT = 'node-xlsx-sparse-opc-2-saxes-6.0.0';

type DateSystem = '1900' | '1904';
type Origin = 'source-file' | 'normalized-file';
type SheetKind = 'worksheet' | 'chartsheet';
interface SheetPart { name: string; order: number; type: SheetKind; state: string; part: string }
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
        sheets.push({ name: title, state, order: sheets.length + 1, type: kind, part: relation.part });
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
  return { archive, mainPart, declaresXml: identified.declaresXml, relations, sheets, definedNames, calculationSettings, dateSystem };
}

function relatedPart(archive: XlsxZip, relations: ReadonlyMap<string, XlsxRelationship>, type: 'sharedStrings' | 'styles'): string | undefined {
  let part: string | undefined;
  for (const relation of relations.values()) {
    if (relationshipKind(relation) !== type) continue;
    if (part || !relation.part || !archive.has(relation.part)) xlsxCorrupt('Workbook has a missing, external or duplicate metadata relationship.');
    part = relation.part;
  }
  return part;
}

async function readSharedStrings(archive: XlsxZip, part: string | undefined, budget: WorkbookBudget, signal?: AbortSignal): Promise<string[]> {
  if (!part) return [];
  const strings: string[] = [];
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
        const { value, bytes } = rich.finish();
        budget.add('sharedStringBytes', bytes);
        strings.push(value);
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
  for (const kind of ['sharedStrings', 'styles'] as const) {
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

export async function inspectXlsx(bytes: Buffer, config: DocumentConfig, signal?: AbortSignal, sheetName?: string): Promise<WorkerResult> {
  const budget = new WorkbookBudget(config, signal);
  const book = await openWorkbook(bytes, config, budget, signal);
  await validateWorkbookArchive(book, budget, signal);
  return { format: 'xlsx', pageCount: null, slideCount: null, hiddenSlides: [], locationKind: 'worksheet-cell', warnings: [],
    ...(sheetName !== undefined ? { worksheet: selectedWorksheet(book.sheets, sheetName).worksheet } : {}) };
}

export async function prepareXlsxRange(bytes: Buffer, config: DocumentConfig, selection: Selection = {}, signal?: AbortSignal) {
  const chosen = normalizeSelection('xlsx', selection, config);
  if (!chosen?.sheet || !chosen.range) throw new DocumentError('INVALID_ARGS', 'Workbook image preparation requires an exact worksheet and closed range.');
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

export async function readXlsxWorkbook(bytes: Buffer, config: DocumentConfig, selection?: Selection, valueOrigin: Origin = 'source-file', signal?: AbortSignal): Promise<{ book: WorkbookIR; warnings: string[] }> {
  if (valueOrigin !== 'source-file' && valueOrigin !== 'normalized-file') {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Workbook value origin must describe a source or normalized file.', {
      stage: 'parse-workbook', reason: 'origin-invalid', backend: 'workbook',
    });
  }
  const budget = new WorkbookBudget(config, signal);
  const maxRangeCells = boundedWorkbookLimit(config.maxRangeCells, 2_000_000, 8_000_000);
  const chosen = normalizeSelection('xlsx', selection, { maxRangeCells }) ?? {};
  const { archive, relations, sheets, dateSystem, calculationSettings, definedNames } = await openWorkbook(bytes, config, budget, signal);
  if (chosen.sheet !== undefined && !sheets.some(sheet => sheet.name === chosen.sheet)) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Requested sheet does not exist. Use an exact name from the workbook inventory.', {
      stage: 'parse-workbook', reason: 'sheet-not-found', backend: 'workbook',
    });
  }
  const sharedStrings = await readSharedStrings(archive, relatedPart(archive, relations, 'sharedStrings'), budget, signal);
  const numberFormats = await readNumberFormats(archive, relatedPart(archive, relations, 'styles'), budget, signal);
  const records: SheetRecord[] = [];
  for (const { part, ...sheet } of sheets) {
    budget.check();
    const expanded = sheet.type === 'worksheet' && (chosen.sheet === undefined ? sheet.state === 'visible' : chosen.sheet === sheet.name);
    const coverage = sheet.type === 'chartsheet' ? 'chartsheet-content-not-interpreted' : 'not-selected';
    if (!expanded) {
      records.push({ ...sheet, expanded, coverage });
      continue;
    }
    const relationships = await readRelationships(archive, part, budget, signal);
    const parsed = await parseWorksheet({ xml: archive.read(part, budget.remaining('xmlBytes')),
      name: sheet.name, selection: chosen, sharedStrings, numberFormats, dateSystem, origin: valueOrigin, relationships, budget, signal });
    records.push({ ...sheet, expanded, coverage: 'stored-cell-records', ...parsed });
  }
  const source = valueOrigin === 'source-file';
  const book = {
    schema: 'sparse-ooxml-node-1', format: 'xlsx', selection: chosen, dateSystem, calculationSettings, definedNames,
    formulaPolicy: source ? 'stored expressions and cached results; no evaluation or recalculation'
      : 'stored expressions and cached results of normalized artifact; no explicit recalculation request; import/export may change caches',
    valueOrigin, sheets: records,
    coverage: {
      cells: 'selected-stored-records', missingCells: 'implicit-blank-not-materialized',
      formulaExpansion: 'shared-formula-expressions-expanded-for-selected-cells; arrays-and-data-tables-not-expanded',
      cacheFreshness: 'unverified', displayFormatting: 'raw-values-plus-format; not-Excel-display-text',
      hyperlinks: 'saved-targets-and-locations; not-followed', phoneticGuides: 'not-interpreted; excluded-from-primary-values',
      charts: 'not-interpreted', images: 'not-interpreted', pivots: 'not-interpreted',
    },
  };
  const warnings = [source ? 'Formula caches are saved results with unverified freshness; no recalculation was performed.'
    : 'Normalized artifact caches have unverified freshness; no explicit recalculation was requested, but import/export may change caches.',
  'Charts, images, pivots and exact display formatting are not interpreted; missing cells are implicit blanks.'];
  return { book, warnings };
}
