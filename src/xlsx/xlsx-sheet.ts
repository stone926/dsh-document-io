import { DEFAULT_CONFIG, positiveConfigValue } from '../config.js';
import type {
  Rectangle,
  Selection,
  WorkbookComment,
  WorksheetAutoFilter,
  WorksheetAutoFilterColumn,
  WorksheetConditionalFormatRule,
  WorksheetConditionalFormatting,
  WorksheetDataValidation,
  WorksheetIR,
  WorksheetObject,
} from '../grid-types.js';
import type { RichCellImageRef, WorksheetFigures } from './xlsx-rich-images.js';
import { columnName, parseAddress, parseRange, worksheetMergeLayout } from '../grid.js';
import { xlsxCorrupt, xlsxTooLarge } from './xlsx-budget.js';
import type { WorkbookBudget } from './xlsx-budget.js';
import { compileSharedFormula, MAX_SHARED_FORMULA_LENGTH } from './xlsx-cell-formula.js';
import type { FormulaTranslation } from './xlsx-cell-formula.js';
import { worksheetCellReader, xmlInteger } from './xlsx-cell.js';
import type { SharedStringEntry, XlsxCell, XlsxCellRecord } from './xlsx-cell.js';
import { relationshipId, relationshipKind } from './xlsx-opc.js';
import type { XlsxRelationship } from './xlsx-opc.js';
import { attr, attributeRecord, isSpreadsheetNamespace, parseXlsxXml, SpreadsheetRichText } from './xlsx-xml.js';
import type { XlsxXmlTag } from './xlsx-xml.js';

const MAX_ROW = 1048576, MAX_COLUMN = 16384;
const MAX_INTERSECTIONS = 2_000_000;
const OBJECT_TYPES = new Set(['drawing', 'legacyDrawing', 'oleObject', 'pivotTablePart', 'tablePart', 'ext']);

export interface WorksheetInput {
  xml: AsyncIterable<Uint8Array>;
  name: string;
  selection?: Selection;
  measure?: (area: Rectangle) => void;
  sharedStrings: readonly SharedStringEntry[];
  numberFormats: readonly (string | undefined)[];
  fontNames?: readonly (string | undefined)[];
  fillColors?: readonly (string | undefined)[];
  dateSystem: '1900' | '1904';
  origin: 'source-file' | 'normalized-file';
  relationships: ReadonlyMap<string, XlsxRelationship>;
  comments?: Map<string, WorkbookComment[]>;
  richImages?: ReadonlyMap<number, RichCellImageRef>;
  figures?: WorksheetFigures;
  maxWorksheetRules?: number;
  budget: WorkbookBudget;
  signal?: AbortSignal;
}

interface LocatedCell { row: number; col: number; cell: XlsxCell }
interface Coordinate { row: number; col: number }
interface Span<T> { area: Rectangle; record: T }
interface MergeRecord { range: string; anchor: string; anchorOutsideSelection: boolean }
interface FormulaRange extends MergeRecord { type: string; expansion: string }
interface SharedAnchor extends Coordinate {
  address: string;
  range?: string;
  area?: Rectangle;
  formula?: string;
  translator?: FormulaTranslation | null;
}
interface Hyperlink { target?: string; external?: boolean; location?: string; display?: string; tooltip?: string }
interface WorksheetEvidence extends Partial<WorksheetIR> { coverage: string }

function sheetAddress(value: string | undefined): Coordinate {
  try { return parseAddress(value); }
  catch { return xlsxCorrupt('Worksheet cell coordinate is invalid.'); }
}

function sheetRange(value: string | undefined): Rectangle {
  try { return parseRange(value); }
  catch { return xlsxCorrupt('Worksheet metadata range is invalid.'); }
}

export function rangeName(area: Rectangle): string {
  const first = `${columnName(area.firstCol)}${area.firstRow}`;
  const last = `${columnName(area.lastCol)}${area.lastRow}`;
  return first === last ? first : `${first}:${last}`;
}

export function contains(area: Rectangle, row: number, col: number): boolean {
  return area.firstRow <= row && row <= area.lastRow && area.firstCol <= col && col <= area.lastCol;
}

export function intersects(a: Rectangle, b: Rectangle): boolean {
  return a.firstRow <= b.lastRow && a.lastRow >= b.firstRow && a.firstCol <= b.lastCol && a.lastCol >= b.firstCol;
}

export function includePoint(area: Rectangle | undefined, row: number, col: number): Rectangle {
  if (!area) return { firstRow: row, firstCol: col, lastRow: row, lastCol: col };
  area.firstRow = Math.min(area.firstRow, row);
  area.firstCol = Math.min(area.firstCol, col);
  area.lastRow = Math.max(area.lastRow, row);
  area.lastCol = Math.max(area.lastCol, col);
  return area;
}

export function sweep<T>(spans: Span<T>[], label: string) {
  if (!spans.length) return () => undefined;
  spans.sort((a, b) => a.area.firstRow - b.area.firstRow);
  let active: Span<T>[] = [], next = 0, currentRow = 0, checks = 0;
  return (row: number, col: number): T | undefined => {
    if (row !== currentRow) {
      currentRow = row;
      active = active.filter(span => span.area.lastRow >= row);
      while (spans[next] && spans[next]!.area.firstRow <= row) {
        const span = spans[next++]!;
        if (span.area.lastRow >= row) active.push(span);
      }
    }
    checks += active.length;
    if (checks > MAX_INTERSECTIONS) {
      xlsxTooLarge(`${label} intersections exceed their processing budget; choose a smaller range.`);
    }
    let match: T | undefined;
    for (const { area, record } of active) if (area.firstCol <= col && col <= area.lastCol) match = record;
    return match;
  };
}

function savedHyperlink(tag: XlsxXmlTag, relations: WorksheetInput['relationships']): Hyperlink {
  const link: Hyperlink = {};
  const relation = relations.get(relationshipId(tag) ?? '');
  if (relation && relationshipKind(relation) === 'hyperlink') {
    link.target = relation.target;
    link.external = relation.external;
  }
  for (const key of ['location', 'display', 'tooltip'] as const) {
    const value = attr(tag, key);
    if (value) link[key] = value;
  }
  return link;
}

function expandFormula(entry: LocatedCell, anchors: Map<string, SharedAnchor>, expanded: Set<string>, budget: WorkbookBudget) {
  const { cell, row, col } = entry;
  if (cell.formulaKind !== 'shared') return;
  const anchor = anchors.get(cell.formulaMetadata?.si ?? '');
  if (!anchor) {
    cell.formulaCoverage = 'shared-anchor-unavailable; expansion-not-performed';
    return;
  }
  cell.formulaAnchor = anchor.address;
  cell.formulaRange = anchor.range;
  if (!anchor.area || !contains(anchor.area, row, col)) {
    cell.formulaCoverage = 'shared-anchor-range-does-not-cover-cell; expansion-not-performed';
  } else if (cell.address === anchor.address) {
    cell.formulaCoverage = 'shared-anchor-expression-stored';
  } else {
    if (anchor.translator === undefined) anchor.translator = anchor.formula ? compileSharedFormula(anchor.formula) ?? null : null;
    const formula = anchor.translator?.(row - anchor.row, col - anchor.col);
    if (formula === undefined) {
      cell.formulaCoverage = 'shared-formula-translation-unsupported; expansion-not-performed';
      return;
    }
    budget.add('expandedFormulaBytes', Buffer.byteLength(formula));
    cell.formula = formula;
    cell.formulaCoverage = 'expanded-from-shared-anchor';
    expanded.add(anchor.address);
  }
}

interface OpenCell extends Coordinate {
  address: string;
  record: XlsxCellRecord;
  selected: boolean;
  nodes: number;
  text?: { element: 'v' | 'f'; chunks: string[] };
  rich?: SpreadsheetRichText;
}

export async function parseWorksheet(input: WorksheetInput): Promise<Partial<WorksheetIR>> {
  const { budget, name, sharedStrings, numberFormats, fontNames, fillColors, dateSystem, origin, comments } = input;
  const { measure } = input;
  const selection = input.selection?.range;
  const selected = selection ? sheetRange(selection) : undefined;
  const cells: LocatedCell[] = [], merged: Span<MergeRecord>[] = [], links: Span<Hyperlink>[] = [];
  const formulaRanges: FormulaRange[] = [], objects: WorksheetObject[] = [];
  const anchors = new Map<string, SharedAnchor>(), anchorIds = new Set<string>();
  const hiddenRows: number[] = [], hiddenColumns: { first: number; last: number }[] = [];
  const columnDeltas = new Int32Array(MAX_COLUMN + 2);
  const seenColumns = new Uint32Array(MAX_COLUMN + 1);
  const readCell = worksheetCellReader(sharedStrings, numberFormats, dateSystem, name, origin, fontNames, fillColors);
  const stack: XlsxXmlTag[] = [];
  let namespace = '', stored: Rectangle | undefined, content: Rectangle | undefined;
  let retainedUnits = 0, anchorUnits = 0;
  let row = 0, lastColumn = 0, hiddenRow = false, dataSeen = false, inData = false;
  let defaultRowsHidden = false, defaultColumnsHidden = false;
  let current: OpenCell | undefined, autoFilter: WorksheetAutoFilter | undefined;
  let autoFilterStartCol = 1;
  let activeFilterCol: WorksheetAutoFilterColumn | undefined;
  const dataValidations: WorksheetDataValidation[] = [];
  let activeValidation: WorksheetDataValidation | undefined;
  let activeValidationField: { key: 'formula1' | 'formula2'; chunks: string[] } | undefined;
  const conditionalFormattings: WorksheetConditionalFormatting[] = [];
  let activeCf: WorksheetConditionalFormatting | undefined;
  let activeCfRule: WorksheetConditionalFormatRule | undefined;
  let activeCfFormula: string[] | undefined;
  const maxRules = positiveConfigValue(input.maxWorksheetRules, Number.MAX_SAFE_INTEGER);
  const { maxObjects } = budget;
  const charge = (value: unknown) => budget.add('artifactBytes', Buffer.byteLength(JSON.stringify(value)) + 1);
  const together = (tag: XlsxXmlTag | undefined, local: string) => tag?.uri === namespace && tag.local === local;

  const storeFormulaRange = (pending: OpenCell) => {
    const formula = pending.record.formula;
    if (!formula) return;
    const { attributes: { t: type, ref: declared, si }, text } = formula;
    if (type !== 'shared' && type !== 'array' && type !== 'dataTable') return;
    const { address, row, col } = pending;
    const area = declared === undefined ? undefined : sheetRange(declared);
    const relevant = !selected || !area || intersects(selected, area);
    if (type === 'shared' && text !== undefined) {
      if (!si || anchorIds.has(si)) xlsxCorrupt('Shared formula anchor identity is missing or duplicated.');
      anchorIds.add(si);
      if (anchorIds.size > maxObjects) xlsxTooLarge('Shared formula anchors exceed their object budget.');
      if (relevant) {
        const formula = text.length < MAX_SHARED_FORMULA_LENGTH ? `=${text}` : undefined;
        if (formula) {
          anchorUnits += formula.length;
          if (anchorUnits > 64 * 1024 * 1024) xlsxTooLarge('Shared formula anchor expressions exceed their storage budget.');
        }
        anchors.set(si, { address, row, col, range: declared, area, formula });
      }
    }
    if (area && relevant) {
      const record = { type, anchor: address, range: rangeName(area), anchorOutsideSelection: !pending.selected,
        expansion: 'not-performed' };
      formulaRanges.push(record);
      charge(record);
    }
    if (formulaRanges.length + anchors.size > maxObjects) xlsxTooLarge('Special formula metadata exceeds its object budget.');
  };

  const storeCell = (pending: OpenCell) => {
    storeFormulaRange(pending);
    const { row, col, address, record } = pending;
    const vmAttr = attr(record.tag, 'vm');
    const vm = vmAttr !== undefined && /^[1-9]\d*$/.test(vmAttr) ? Number(vmAttr) : undefined;
    const richImage = vm !== undefined ? input.richImages?.get(vm) : undefined;
    if (richImage) input.figures?.number(richImage.target);
    if (!pending.selected) return;
    const cell = readCell(address, hiddenRow, record);
    if (richImage) {
      cell.richImage = { ...richImage };
    }
    const annotations = comments?.get(address);
    if (annotations) {
      cell.comments = annotations;
      comments!.delete(address);
    }
    if (annotations || richImage || record.formula || record.cache || attr(record.tag, 't') === 'inlineStr') {
      content = includePoint(content, row, col);
      retainedUnits += 72 + (cell.formula?.length ?? 0) + (cell.numberFormat?.length ?? 0);
      for (const value of [cell.value, cell.cached?.value, cell.rawNumericText]) {
        if (typeof value === 'string') retainedUnits += value.length;
      }
      if (retainedUnits > budget.remaining('artifactBytes')) {
        xlsxTooLarge('Workbook IR exceeds its artifact budget; choose a smaller selection.');
      }
    }
    cells.push({ cell, row, col });
  };

  await parseXlsxXml(input.xml, budget, {
    open(tag) {
      const parent = stack.at(-1);
      stack.push(tag);
      const depth = stack.length;
      if (depth === 1) {
        if (tag.local !== 'worksheet' || !isSpreadsheetNamespace(tag.uri)) {
          xlsxCorrupt('Workbook XML part has an invalid worksheet root element.');
        }
        namespace = tag.uri;
      }
      if (current) {
        if (++current.nodes > maxObjects) xlsxTooLarge('Workbook cell XML nodes exceed the per-record object budget.');
        if (measure) {
          if (depth === 5 && tag.uri === namespace && (tag.local === 'v' || tag.local === 'f' || tag.local === 'is')) {
            current.selected = true;
          }
          return;
        }
        if (current.text && depth > 5) xlsxCorrupt('Workbook cell value or formula contains a nested element.');
        if (current.rich) current.rich.open(tag);
        else if (depth === 5 && tag.uri === namespace) {
          if (tag.local === 'f' && !current.record.formula) {
            const attributes = attributeRecord(tag);
            current.record.formula = { attributes };
            if (current.selected || attributes.t === 'shared') current.text = { element: 'f', chunks: [] };
          } else if (current.selected && tag.local === 'v' && !current.record.cache) {
            current.record.cache = {};
            current.text = { element: 'v', chunks: [] };
          } else if (current.selected && tag.local === 'is' && current.record.inline === undefined
            && attr(current.record.tag, 't') === 'inlineStr') {
            current.rich = new SpreadsheetRichText(budget.maxTextChars, Math.max(0, budget.remaining('artifactBytes') - retainedUnits),
              'Workbook IR exceeds its artifact budget; choose a smaller selection.');
          }
        }
        return;
      }
      if (depth === 2 && together(tag, 'sheetFormatPr')) {
        const savedHeight = attr(tag, 'defaultRowHeight'), savedWidth = attr(tag, 'defaultColWidth');
        defaultRowsHidden = ['1', 'true'].includes(attr(tag, 'zeroHeight') ?? '')
          || (savedHeight !== undefined && Number(savedHeight) === 0);
        defaultColumnsHidden = savedWidth !== undefined && Number(savedWidth) === 0;
        return;
      }
      if (inData && depth === 3 && together(tag, 'row')) {
        const declared = attr(tag, 'r');
        const nextRow = declared === undefined ? row + 1 : xmlInteger(declared);
        if (!(nextRow > row && nextRow <= MAX_ROW)) xlsxCorrupt('Worksheet row order or coordinate is invalid.');
        row = nextRow;
        lastColumn = 0;
        const explicitHidden = attr(tag, 'hidden');
        const height = attr(tag, 'ht');
        const zeroHeight = height !== undefined && Number(height) === 0;
        const positiveHeight = height !== undefined && Number(height) > 0;
        hiddenRow = ['1', 'true'].includes(explicitHidden ?? '')
          || zeroHeight
          || (defaultRowsHidden && explicitHidden !== '0' && explicitHidden !== 'false' && !positiveHeight);
        if (hiddenRow) { hiddenRows.push(row); charge(row); }
        return;
      }
      if (inData && depth === 4 && together(parent, 'row') && together(tag, 'c')) {
        budget.add('storedCells');
        const declared = attr(tag, 'r');
        const coordinate = declared === undefined ? { row, col: lastColumn + 1 } : sheetAddress(declared);
        if (coordinate.col > MAX_COLUMN) xlsxCorrupt('Worksheet cell coordinate is invalid.');
        const address = `${columnName(coordinate.col)}${coordinate.row}`;
        if (declared !== undefined && declared !== address) {
          xlsxCorrupt('Worksheet cell coordinates must be canonical A1 addresses.');
        }
        if (coordinate.row !== row || seenColumns[coordinate.col] === row) {
          xlsxCorrupt('Worksheet cell records are duplicated or outside their row.');
        }
        seenColumns[coordinate.col] = row;
        lastColumn = coordinate.col;
        stored = includePoint(stored, row, coordinate.col);
        const inSelection = !measure && (!selected || contains(selected, row, coordinate.col));
        if (inSelection) budget.add('selectedCells');
        current = { ...coordinate, address, record: { tag }, selected: inSelection, nodes: 1 };
        return;
      }
      budget.add('objects');
      if (depth === 3 && together(parent, 'autoFilter') && autoFilter) autoFilter.savedCriteriaPresent = true;
      if (tag.uri !== namespace || inData) return;
      const type = tag.local;
      if (measure && type !== 'sheetData' && type !== 'drawing') {
        if (depth === 3 && ((type === 'mergeCell' && together(parent, 'mergeCells'))
          || (type === 'hyperlink' && together(parent, 'hyperlinks')))) measure(sheetRange(attr(tag, 'ref')));
        return;
      }
      if (depth === 2 && type === 'sheetData') {
        if (dataSeen) xlsxCorrupt('Worksheet contains duplicate cell-data sections.');
        dataSeen = inData = true;
      } else if (depth === 2 && type === 'autoFilter') {
        const ref = attr(tag, 'ref') ?? null;
        if (ref) {
          try { autoFilterStartCol = parseRange(ref).firstCol; } catch { autoFilterStartCol = 1; }
        }
        autoFilter = { range: ref, savedCriteriaPresent: false, applied: 'not-reexecuted' };
      } else if (autoFilter && depth === 3 && type === 'filterColumn' && together(parent, 'autoFilter')) {
        const colIdRaw = attr(tag, 'colId');
        const colId = colIdRaw !== undefined && /^\d+$/u.test(colIdRaw) ? Number(colIdRaw) : undefined;
        if (colId !== undefined && (autoFilter.columns?.length ?? 0) < maxRules) {
          const absCol = autoFilterStartCol + colId;
          activeFilterCol = {
            colId,
            ...(absCol >= 1 && absCol <= MAX_COLUMN ? { column: columnName(absCol) } : {}),
          };
        }
      } else if (activeFilterCol && depth === 4 && type === 'filters') {
        if (['1', 'true'].includes(attr(tag, 'blank') ?? '')) activeFilterCol.blank = true;
      } else if (activeFilterCol && depth === 5 && type === 'filter' && together(parent, 'filters')) {
        const val = attr(tag, 'val');
        if (val !== undefined) {
          const vals = (activeFilterCol.values ??= []);
          if (vals.length < 64) vals.push(val);
        }
      } else if (activeFilterCol && depth === 4 && type === 'customFilters') {
        if (['1', 'true'].includes(attr(tag, 'and') ?? '')) activeFilterCol.customAnd = true;
      } else if (activeFilterCol && depth === 5 && type === 'customFilter' && together(parent, 'customFilters')) {
        const op = attr(tag, 'operator') ?? 'equal';
        const val = attr(tag, 'val');
        const list = (activeFilterCol.custom ??= []);
        if (list.length < 16) list.push({ operator: op, ...(val !== undefined ? { val } : {}) });
      } else if (activeFilterCol && depth === 4 && type === 'dynamicFilter') {
        const dynType = attr(tag, 'type');
        if (dynType) activeFilterCol.dynamicType = dynType;
      } else if (activeFilterCol && depth === 4 && type === 'top10') {
        activeFilterCol.top10 = {
          top: attr(tag, 'top') !== '0' && attr(tag, 'top') !== 'false',
          percent: ['1', 'true'].includes(attr(tag, 'percent') ?? ''),
          ...(attr(tag, 'val') !== undefined ? { val: attr(tag, 'val') } : {}),
        };
      } else if (depth === 3 && type === 'dataValidation' && together(parent, 'dataValidations')) {
        if (dataValidations.length < maxRules) {
          const sqref = attr(tag, 'sqref')?.trim();
          const vType = attr(tag, 'type')?.trim() || 'none';
          if (sqref) {
            const operator = attr(tag, 'operator')?.trim();
            const allowBlankRaw = attr(tag, 'allowBlank');
            const promptTitle = attr(tag, 'promptTitle')?.trim();
            const prompt = attr(tag, 'prompt')?.trim();
            const errorTitle = attr(tag, 'errorTitle')?.trim();
            const error = attr(tag, 'error')?.trim();
            activeValidation = {
              sqref,
              type: vType,
              ...(operator ? { operator } : {}),
              ...(allowBlankRaw !== undefined ? { allowBlank: allowBlankRaw === '1' || allowBlankRaw === 'true' } : {}),
              ...(promptTitle ? { promptTitle } : {}),
              ...(prompt ? { prompt } : {}),
              ...(errorTitle ? { errorTitle } : {}),
              ...(error ? { error } : {}),
            };
          }
        }
      } else if (activeValidation && depth === 4 && (type === 'formula1' || type === 'formula2') && together(parent, 'dataValidation')) {
        activeValidationField = { key: type, chunks: [] };
      } else if (depth === 2 && type === 'conditionalFormatting') {
        const sqref = attr(tag, 'sqref')?.trim();
        if (sqref && conditionalFormattings.length < maxRules) {
          activeCf = { sqref, rules: [] };
        }
      } else if (activeCf && depth === 3 && type === 'cfRule' && together(parent, 'conditionalFormatting')) {
        if (activeCf.rules.length < maxRules) {
          const rType = attr(tag, 'type')?.trim() || 'expression';
          const operator = attr(tag, 'operator')?.trim();
          const priorityRaw = attr(tag, 'priority')?.trim();
          const dxfIdRaw = attr(tag, 'dxfId')?.trim();
          const textVal = attr(tag, 'text')?.trim();
          const stopIfTrue = ['1', 'true'].includes(attr(tag, 'stopIfTrue') ?? '');
          activeCfRule = {
            type: rType,
            ...(operator ? { operator } : {}),
            ...(priorityRaw && /^\d+$/u.test(priorityRaw) ? { priority: Number(priorityRaw) } : {}),
            ...(dxfIdRaw && /^\d+$/u.test(dxfIdRaw) ? { dxfId: Number(dxfIdRaw) } : {}),
            ...(textVal ? { text: textVal } : {}),
            ...(stopIfTrue ? { stopIfTrue: true } : {}),
          };
        }
      } else if (activeCfRule && depth === 5 && type === 'cfvo') {
        (activeCfRule.thresholds ??= []).push({ type: attr(tag, 'type') ?? '?', value: attr(tag, 'val'),
          inclusive: !['0', 'false'].includes(attr(tag, 'gte') ?? '') });
      } else if (activeCfRule && depth === 4 && type === 'formula' && together(parent, 'cfRule')) {
        activeCfFormula = [];
      } else if (depth === 3 && type === 'col' && together(parent, 'cols')) {
        const first = xmlInteger(attr(tag, 'min') ?? '0'), last = xmlInteger(attr(tag, 'max') ?? '0');
        if (!(first >= 1 && first <= last && last <= MAX_COLUMN)) {
          xlsxCorrupt('Column metadata exceeds worksheet bounds.');
        }
        const colWidth = attr(tag, 'width');
        if (['1', 'true'].includes(attr(tag, 'hidden') ?? '') || (colWidth !== undefined && Number(colWidth) === 0)) {
          columnDeltas[first] = columnDeltas[first]! + 1;
          columnDeltas[last + 1] = columnDeltas[last + 1]! - 1;
          const span = { first, last };
          hiddenColumns.push(span);
          charge(span);
        }
      } else if (depth === 3 && type === 'mergeCell' && together(parent, 'mergeCells')) {
        const area = sheetRange(attr(tag, 'ref'));
        if (!selected || intersects(selected, area)) {
          const anchor = `${columnName(area.firstCol)}${area.firstRow}`;
          const record = { anchor, range: rangeName(area), anchorOutsideSelection: Boolean(selected && !contains(selected, area.firstRow, area.firstCol)) };
          merged.push({ area, record });
          charge(record);
        }
      } else if (depth === 3 && type === 'hyperlink' && together(parent, 'hyperlinks')) {
        const area = sheetRange(attr(tag, 'ref'));
        const hyperlink = savedHyperlink(tag, input.relationships);
        links.push({ area, record: hyperlink });
        charge({ range: rangeName(area), ...hyperlink });
      } else if (OBJECT_TYPES.has(type) && (type !== 'drawing' || depth === 2)) {
        const progId = type === 'oleObject' ? attr(tag, 'progId')?.trim() : undefined;
        const objName = type === 'oleObject' ? attr(tag, 'name')?.trim() : undefined;
        const object = {
          type,
          relationship: relationshipId(tag) ?? null,
          coverage: 'not-interpreted',
          ...(progId ? { progId } : {}),
          ...(objName ? { name: objName } : {}),
        };
        objects.push(object);
        charge(object);
      }
    },
    text(value) {
      if (current?.rich) current.rich.text(value);
      else if (current?.text && stack.length === 5 && value) current.text.chunks.push(value);
      else if (activeValidationField && stack.length === 4 && value) activeValidationField.chunks.push(value);
      else if (activeCfFormula && stack.length === 4 && value) activeCfFormula.push(value);
    },
    close(tag) {
      const depth = stack.length;
      if (current?.rich) {
        if (depth === 5) {
          const finished = current.rich.finish();
          current.record.inline = finished.value;
          if (finished.runs) current.record.inlineRuns = finished.runs;
          current.rich = undefined;
        } else current.rich.close(tag);
      } else if (current?.text && depth === 5) {
        const { element, chunks } = current.text;
        if (chunks.length) {
          const field = element === 'f' ? current.record.formula! : current.record.cache!;
          field.text = chunks.join('');
        }
        current.text = undefined;
      } else if (current && depth === 4) {
        if (measure) {
          if (current.selected || attr(current.record.tag, 'vm') !== undefined) {
            measure({ firstRow: current.row, lastRow: current.row, firstCol: current.col, lastCol: current.col });
          }
        } else storeCell(current);
        current = undefined;
      } else if (inData && depth === 2) inData = false;
      else if (activeFilterCol && depth === 3) {
        if (activeFilterCol.values?.length || activeFilterCol.blank || activeFilterCol.custom?.length
          || activeFilterCol.dynamicType || activeFilterCol.top10) {
          (autoFilter!.columns ??= []).push(activeFilterCol);
        }
        activeFilterCol = undefined;
      } else if (activeValidationField && depth === 4) {
        const joined = activeValidationField.chunks.join('').trim();
        if (joined && activeValidation) activeValidation[activeValidationField.key] = joined.slice(0, 1024);
        activeValidationField = undefined;
      } else if (activeValidation && depth === 3) {
        dataValidations.push(activeValidation);
        charge(activeValidation);
        activeValidation = undefined;
      } else if (activeCfFormula && depth === 4) {
        const joined = activeCfFormula.join('').trim();
        if (joined && activeCfRule) (activeCfRule.formulas ??= []).push(joined);
        activeCfFormula = undefined;
      } else if (activeCfRule && depth === 3) {
        if (activeCf) activeCf.rules.push(activeCfRule);
        activeCfRule = undefined;
      } else if (activeCf && depth === 2) {
        if (activeCf.rules.length) {
          conditionalFormattings.push(activeCf);
          charge(activeCf);
        }
        activeCf = undefined;
      }
      stack.pop();
    },
  }, input.signal);

  if (measure) return { objects };
  if (comments?.size) {
    const hidden = new Set(hiddenRows);
    for (const [address, annotations] of comments) {
      const { row, col } = sheetAddress(address);
      if (selected && !contains(selected, row, col)) continue;
      budget.add('selectedCells');
      content = includePoint(content, row, col);
      cells.push({ row, col, cell: { sheet: name, address, kind: 'missing',
        hiddenRow: hidden.has(row), hiddenColumn: false, comments: annotations } });
    }
  }
  for (const { area } of merged) {
    const clipped = selected ? {
      firstRow: Math.max(area.firstRow, selected.firstRow),
      firstCol: Math.max(area.firstCol, selected.firstCol),
      lastRow: Math.min(area.lastRow, selected.lastRow),
      lastCol: Math.min(area.lastCol, selected.lastCol),
    } : area;
    content = includePoint(content, clipped.firstRow, clipped.firstCol);
    if (worksheetMergeLayout(clipped)) {
      content = includePoint(content, clipped.lastRow, clipped.lastCol);
    }
  }
  const trimmedCount = cells.length;
  const retained = selected ? cells : cells.filter(({ row, col }) => content && row <= content.lastRow && col <= content.lastCol);
  const trimmed = trimmedCount - retained.length;
  retained.sort((a, b) => a.row - b.row || a.col - b.col);
  const mergeAt = sweep(merged.slice(), 'Merge'), linkAt = sweep(links.slice(), 'Hyperlink');
  let columnDepth = 0;
  const hiddenColumn = columnDeltas.map(delta => (columnDepth += delta) > 0 ? 1 : 0);
  const expanded = new Set<string>();
  for (const entry of retained) {
    budget.check();
    const { row, col, cell } = entry;
    cell.hiddenColumn = hiddenColumn[col] === 1;
    const link = linkAt(row, col), merge = mergeAt(row, col);
    if (link) cell.hyperlink = { ...link };
    if (merge) {
      cell.mergeAnchor = merge.anchor;
      if (cell.address !== merge.anchor && (cell.kind === 'formula' || cell.value !== undefined && cell.value !== '')) {
        cell.mergeWarning = 'Stored follower content retained; not an independent logical merged value';
      }
    }
    expandFormula(entry, anchors, expanded, budget);
    budget.addCellJson(Buffer.byteLength(JSON.stringify(cell)));
  }
  for (const record of formulaRanges) {
    if (record.type === 'shared') {
      record.expansion = expanded.has(record.anchor) ? 'selected-followers-expanded' : 'no-selected-follower-expanded';
      budget.add('artifactBytes', record.expansion.length - 'not-performed'.length);
    }
  }
  const metadata: WorksheetEvidence = { coverage: 'stored-cell-records-and-comment-anchors', selectedRange: selection,
    contentRange: content ? rangeName(content) : undefined, autoFilter,
    ...(dataValidations.length ? { dataValidations } : {}),
    ...(conditionalFormattings.length ? { conditionalFormattings } : {}) };
  if (trimmed && stored) {
    metadata.storedRange = rangeName(stored);
    metadata.trimmedStyleOnlyBlankCells = trimmed;
    metadata.extentCoverage = 'style-only-blank-records-outside-content-range-excluded';
  }
  charge(metadata);
  return Object.assign(metadata, { cells: retained.map(entry => entry.cell), merges: merged.map(entry => entry.record),
    hiddenRows, hiddenColumns,
    ...(defaultRowsHidden ? { defaultRowsHidden: true } : {}),
    ...(defaultColumnsHidden ? { defaultColumnsHidden: true } : {}),
    objects, formulaRanges, hyperlinks: links.map(({ area, record }) => ({ range: rangeName(area), ...record })) });
}
