import { openOfficeCompound } from '../office/legacy-container.js';
import { identifyCfbDocument } from '../cfb/cfb-directory.js';
import { DocumentError } from '../errors.js';
import type { Selection, WorkbookIR } from '../grid-types.js';
import { normalizeSelection } from '../selection.js';
import type { DocumentConfig } from '../service-types.js';
import type { WorksheetProbe } from '../view/worksheet-reference.js';
import { corruptLegacy } from '../office/legacy-office-errors.js';
import { chartSheet, finishCharts } from './biff-charts.js';
import { pictureStore, type ChartSubstream } from './biff-drawings.js';
import { collectWorkbookMediaImages, WorksheetFigures } from './xlsx-rich-images.js';
import { biffFormula, type FormulaContext } from './biff-formula.js';
import { BiffReader, BOF, continued, requireBytes } from './biff-records.js';
import { biffString, sharedTable } from './biff-strings.js';
import { readBiffSheet } from './biff-sheet.js';
import { resolveSheetRefs, type SheetRef } from './legacy-xls.js';
import { resolveAreas } from './xlsx-areas.js';
import { WorkbookBudget, xlsxTooLarge } from './xlsx-budget.js';
import type { SharedStringEntry } from './xlsx-cell.js';
import type { readXlsxWorkbook } from './xlsx-package.js';
import { unselectedWorksheet, workbookWarnings } from './xlsx-projections.js';
import { INDEXED_COLORS, workbookNumberFormat } from './xlsx-styles.js';

export interface BinarySheet extends SheetRef {
  type: 'worksheet' | 'chartsheet';
  end: number;
  directoryOffset: number;
}

function internalReferences(bytes: Buffer[], self: Set<number>, sheets: SheetRef[]) {
  const result: (string | undefined)[] = [];
  for (const data of bytes) {
    requireBytes(data, 2);
    const count = data.readUInt16LE(0);
    requireBytes(data, 2 + 6 * count);
    for (let i = 0; i < count; i++) {
      const n = 2 + 6 * i;
      const a = sheets[data.readUInt16LE(n + 2)], b = sheets[data.readUInt16LE(n + 4)];
      if (!self.has(data.readUInt16LE(n)) || !a || !b) { result.push(undefined); continue; }
      const name = a === b ? a.name : a.name + ':' + b.name;
      result.push(/^[a-z_][a-z0-9_.]*$/iu.test(name) ? name + '!' : "'" + name.replaceAll("'", "''") + "'!");
    }
  }
  return result;
}

export function biffGlobals(bytes: Buffer, config: DocumentConfig, inventory: boolean) {
  const budget = new WorkbookBudget(config);
  const file = openOfficeCompound(bytes, config);
  try {
    const top = identifyCfbDocument(file, true);
    const main = file.stream('Workbook'), alt = file.stream('Book');
    if (top !== 'xls' || main && alt) corruptLegacy('Expected one active BIFF workbook stream.');
    const stream = main ?? alt;
    if (!stream) corruptLegacy('BIFF workbook stream is missing.');
    const reader = new BiffReader(stream, budget);
    const directory: number[] = [], drawingGroup: Buffer[] = [];
    const refs: Buffer[] = [], formats = new Map<number, string>(), styles: Buffer[] = [];
    const fonts: (string | undefined)[] = [], colors = INDEXED_COLORS.slice();
    let strings: SharedStringEntry[] = [], seenSst = false;
    let dateSystem: '1900' | '1904' = '1900', codepage: number | undefined, version = 0;
    let firstSheet = 0, bookIndex = 0;
    const internal = new Set<number>(), xti: Buffer[] = [], labels: Buffer[] = [];
    const calculationSettings: Record<string, string> = {};
    const iter = reader.records(0);
    let item = iter.next();
    while (!item.done) {
      const { type, data, offset } = item.value;
      if (type === BOF) {
        requireBytes(data, 4);
        version = data.readUInt16LE(0);
        if (![0x500, 0x600].includes(version) || data.readUInt16LE(2) !== 5) {
          throw new DocumentError('DOCUMENT_UNSUPPORTED', 'Expected a BIFF5 or BIFF8 workbook globals stream.');
        }
      } else if (type === 0x42) {
        requireBytes(data, 2);
        codepage = data.readUInt16LE(0);
      } else if (type === 0x85) {
        if (refs.length >= Math.min(65535, budget.maxSheets)) xlsxTooLarge('Too many BIFF sheets.');
        refs.push(data);
        directory.push(offset);
      } else if (type === 0x0a) firstSheet = offset + 4 + data.length;
      else if (!inventory) {
        if (type === 0xeb) {
          const { chunks, next } = continued(item.value, iter);
          for (const chunk of chunks) drawingGroup.push(chunk);
          item = next;
          continue;
        }
        if (type === 0xfc) {
          if (seenSst) corruptLegacy('Duplicate BIFF shared-string table.');
          seenSst = true;
          const { chunks, next } = continued(item.value, iter);
          strings = sharedTable(chunks, fonts, budget);
          item = next;
          continue;
        }
        if (type === 0x22) {
          requireBytes(data, 2);
          dateSystem = data.readUInt16LE(0) ? '1904' : '1900';
        } else if (type === 0x31) {
          requireBytes(data, 15);
          if (fonts.length === 4) fonts.push(undefined); // index 4 is reserved
          fonts.push(biffString(data, 15, data[14]!, version, codepage));
        } else if (type === 0x41e) {
          requireBytes(data, version === 0x600 ? 4 : 3);
          const name = version === 0x600 ? biffString(data, 4, data.readUInt16LE(2), version)
            : biffString(data, 3, data[2]!, version, codepage);
          formats.set(data.readUInt16LE(0), name);
        } else if (type === 0xe0) {
          requireBytes(data, 4);
          styles.push(data);
        } else if (type === 0x92) {
          requireBytes(data, 2);
          const count = Math.min(56, data.readUInt16LE(0));
          requireBytes(data, 2 + count * 4);
          for (let i = 0; i < count; i++) colors[i + 8] = data.toString('hex', 2 + 4 * i, 5 + 4 * i).toUpperCase();
        } else if (type === 0x1ae) {
          if (data.length === 4 && data.readUInt16LE(2) === 0x0401) internal.add(bookIndex);
          bookIndex++;
        } else if (version === 0x600 && type === 0x17) {
          const { chunks, next } = continued(item.value, iter);
          xti.push(chunks.length === 1 ? data : Buffer.concat(chunks));
          item = next;
          continue;
        } else if (version === 0x600 && type === 0x18) labels.push(data);
        else if (type === 0x0d && data.length === 2) {
          calculationSettings.calcMode = ['autoNoTable', 'manual', 'auto'][data.readInt16LE(0) + 1] ?? 'unknown';
        }
      }
      item = iter.next();
    }
    const raw = resolveSheetRefs(stream.size, version, 5, codepage, refs);
    const offsets = raw.map(s => s.offset).sort((a, b) => a - b);
    if (!firstSheet || offsets[0]! < firstSheet) corruptLegacy('BIFF sheet overlaps workbook globals.');
    const ends = new Map(offsets.map((at, i) => [at, offsets[i + 1] ?? stream.size]));
    const sheets = raw.map((entry): BinarySheet => {
      const end = ends.get(entry.offset)!;
      const { type, next } = reader.header(entry.offset, end);
      if (type !== BOF || next < entry.offset + 8) corruptLegacy('Invalid BIFF sheet offset.');
      const start = stream.read(entry.offset + 4, 4);
      if (start.readUInt16LE(0) !== version || start.readUInt16LE(2) !== (entry.kind === 2 ? 0x20 : entry.kind === 0 ? 0x10 : -1)) {
        throw new DocumentError('DOCUMENT_PAGE_MAPPING_UNAVAILABLE', 'Unsupported or inconsistent BIFF sheet type.');
      }
      return { ...entry, directoryOffset: directory[entry.order - 1]!, type: entry.kind === 2 ? 'chartsheet' : 'worksheet', end };
    });
    const externalSheets = internalReferences(xti, internal, raw);
    const names = labels.map(data => data.length >= 15 && !(data.readUInt16LE(0) & 0x20)
      ? biffString(data, 14, data[3]!, version) : undefined);
    const formula: FormulaContext = { names, externalSheets, version, codepage };
    const filters = new Map<number, string>();
    const definedNames = labels.flatMap((data, index) => {
      const name = names[index];
      if (data.length < 15) return [];
      const start = 15 + data[3]! * (1 + data[14]!);
      const end = start + data.readUInt16LE(4);
      const expression = end <= data.length ? biffFormula(data.subarray(start, end), formula, 1, 1) : undefined;
      const scope = data.readUInt16LE(8);
      if (!name) {
        if ((data[0]! & 0x20) && data[15] === 13 && expression && scope && data[start] === 0x3b) {
          const area = expression.split('!').at(-1)?.replaceAll('$', '');
          if (area && /^[A-Z]+\d+:[A-Z]+\d+$/u.test(area)) filters.set(scope, area);
        }
        return [];
      }
      return [{ name, expression, ...(scope && { localSheetId: String(scope - 1) }), hidden: Boolean(data[0]! & 1) }];
    });
    return { reader, file, sheets, stream: main ? 'Workbook' : 'Book', dateSystem, formula, strings,
      definedNames, calculationSettings, filters, budget, charts: [] as ChartSubstream[],
      pictures: pictureStore(drawingGroup, config.maxUncompressedBytes), figures: sheets.map(() => new WorksheetFigures()),
      formats: styles.map(xf => workbookNumberFormat(formats, xf.readUInt16LE(2))),
      fontNames: styles.map(xf => fonts[xf.readUInt16LE(0)]),
      fills: styles.map(xf => version === 0x600 && xf.length >= 20 && (xf.readUInt16LE(16) >> 10) === 1
        ? colors[xf[18]! & 127] : undefined) };
  } catch (error) { file.close(); throw error; }
}

export type BinaryWorkbook = ReturnType<typeof biffGlobals>;

export async function inspectBiffInventory(bytes: Buffer, config: DocumentConfig, probe?: WorksheetProbe) {
  const book = biffGlobals(bytes, config, true);
  try {
    const sheetNames = book.sheets.map(sheet => sheet.name);
    if (!probe) return { sheetNames };
    const selections = await resolveAreas(book.sheets, probe, async (sheet, measure) => {
      readBiffSheet(book, sheet, {}, measure);
    }, config.maxRangeCells);
    return { sheetNames, selections };
  } finally { book.file.close(); }
}

export async function readBiffWorkbook(bytes: Buffer, config: DocumentConfig, selection?: Selection,
  allWorksheets = false): ReturnType<typeof readXlsxWorkbook> {
  const chosen = normalizeSelection('xls', selection, config) ?? {};
  const binary = biffGlobals(bytes, config, false);
  try {
    if (chosen.sheet !== undefined && !binary.sheets.some(s => s.name === chosen.sheet)) {
      throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Requested sheet does not exist. Use an exact name from the workbook inventory.',
        { stage: 'parse-workbook', reason: 'sheet-not-found' });
    }
    const sheets = binary.sheets.map(sheet => {
      const { order, type, state, name } = sheet;
      const identity = { order, type, state, name };
      if (chosen.sheet === undefined ? !allWorksheets && state !== 'visible' : name !== chosen.sheet) return unselectedWorksheet(identity);
      if (type === 'chartsheet') {
        if (chosen.range) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Chart sheets have no cell ranges.');
        return { ...identity, expanded: true, ...chartSheet(binary, sheet) };
      }
      return { ...identity, expanded: true, ...readBiffSheet(binary, sheet, chosen) };
    });
    finishCharts(binary, sheets, config.maxRangeCells);
    const book: WorkbookIR = { sheets, selection: chosen, dateSystem: binary.dateSystem, definedNames: binary.definedNames,
      calculationSettings: binary.calculationSettings, valueOrigin: 'source-file',
      formulaPolicy: 'saved expressions and results; no evaluation or recalculation',
      coverage: { source: binary.stream, ...(binary.file.tailPaddingBytes && { unusedTailBytes: binary.file.tailPaddingBytes }),
        biffVersion: binary.formula.version, codepage: binary.formula.codepage,
        cells: 'selected-stored-records', cacheFreshness: 'unverified', missingCells: 'implicit-blank-unless-annotated' } };
    const { images: mediaImages, files: mediaImageFiles } = await collectWorkbookMediaImages(binary.pictures, sheets, config, binary.figures);
    const warnings = [...binary.file.warnings, ...workbookWarnings(book)];
    return { book, warnings, maxCellJsonBytes: binary.budget.maxCellJsonBytes,
      embeddedDocuments: [], embeddedFiles: new Map(), mediaImages, mediaImageFiles };
  } finally { binary.file.close(); }
}
