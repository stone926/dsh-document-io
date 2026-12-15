import { parseRange } from '../grid.js';
import { editOfficeXml, officeOpenTag } from '../office/office-xml-edits.js';
import type { XmlToken } from '../office/office-xml-edits.js';
import type { DocumentConfig } from '../service-types.js';
import { WorkbookBudget, xlsxCorrupt } from './xlsx-budget.js';
import { attr, isSpreadsheetNamespace } from './xlsx-xml.js';
import type { XlsxZip } from './xlsx-zip.js';

export const WORKSHEET_REVEAL_SCHEMA = 'worksheet-range-reveal-1';

interface RangeWorksheet { name: string; state: string; order: number; part: string }

function editedName(token: XmlToken, local: string) {
  return token.tag.prefix ? `${token.tag.prefix}:${local}` : local;
}

const enabled = (value?: string) => value === '1' || value === 'true';
const filterCriteria = new Set(['filters', 'customFilters', 'dynamicFilter', 'top10', 'colorFilter', 'iconFilter']);

function coordinate(value: string | undefined, max: number, fallback?: number) {
  if (value === undefined && fallback !== undefined) return fallback;
  const number = Number(value);
  if (!Number.isSafeInteger(number) || number < 1 || number > max) return xlsxCorrupt('Worksheet dimension has an invalid coordinate.');
  return number;
}

export async function revealWorksheet(archive: XlsxZip, mainPart: string, sheet: RangeWorksheet, range: string | undefined, config: DocumentConfig, signal?: AbortSignal) {
  const selected = range ? parseRange(range) : undefined, budget = new WorkbookBudget(config, signal);
  const sheetPart = archive.physicalName(sheet.part)!;
  const path: string[] = [];
  let previousRow = 0, defaultHeight = '15', defaultWidth = '8.43', defaultRowsHidden = false, defaultColumnsHidden = false;
  let revealedRowRecords = 0, revealedColumnSpans = 0, worksheetFilterRemoved = false;
  let sheetProperties: XmlToken | undefined, filterStart: number | undefined, filterActive = false;
  let columnEdit: { start: number; replacement: string } | undefined;
  const worksheet = await editOfficeXml(archive, sheetPart, budget, (event, token, replace) => {
    const { tag, start, end } = token;
    if (event === 'close') {
      if (path.length === 3 && path[1] === 'cols' && path[2] === 'col' && columnEdit) {
        replace(columnEdit.start, end, columnEdit.replacement);
        columnEdit = undefined;
      }
      if (path.length === 2 && path[1] === 'autoFilter' && filterStart !== undefined) {
        if (filterActive) {
          replace(filterStart, end, '');
          if (sheetProperties && enabled(attr(sheetProperties.tag, 'filterMode'))) {
            replace(sheetProperties.start, sheetProperties.end, officeOpenTag(sheetProperties.tag, { filterMode: '0' }));
          }
          worksheetFilterRemoved = true;
        }
        filterStart = undefined;
      }
      path.pop();
      return;
    }
    const local = isSpreadsheetNamespace(tag.uri) ? tag.local : '';
    path.push(local);
    if (path.length === 1 && local !== 'worksheet') xlsxCorrupt('Selected worksheet has an invalid root element.');
    if (path.length === 2 && local === 'sheetPr') sheetProperties = token;
    if (path.length === 2 && local === 'sheetFormatPr') {
      const savedHeight = attr(tag, 'defaultRowHeight'), savedWidth = attr(tag, 'defaultColWidth');
      if (Number(savedHeight) > 0) defaultHeight = savedHeight!;
      if (Number(savedWidth) > 0) defaultWidth = savedWidth!;
      const zeroHeight = savedHeight !== undefined && Number(savedHeight) === 0;
      defaultRowsHidden = enabled(attr(tag, 'zeroHeight')) || zeroHeight;
      defaultColumnsHidden = savedWidth !== undefined && Number(savedWidth) === 0;
      if (defaultRowsHidden || defaultColumnsHidden) replace(start, end, officeOpenTag(tag, {
        ...(defaultRowsHidden ? { zeroHeight: '0', ...(zeroHeight ? { defaultRowHeight: defaultHeight } : {}) } : {}),
        ...(defaultColumnsHidden ? { defaultColWidth: defaultWidth } : {}),
      }));
    }
    if (path.length === 2 && local === 'autoFilter') {
      const reference = attr(tag, 'ref');
      if (reference && !tag.isSelfClosing) {
        const filtered = parseRange(reference);
        if (!selected || (filtered.firstRow < selected.lastRow && filtered.lastRow >= selected.firstRow)) {
          filterStart = start;
          filterActive = enabled(sheetProperties && attr(sheetProperties.tag, 'filterMode'));
        }
      }
    }
    if (filterStart !== undefined && path.length === 4 && path[2] === 'filterColumn' && filterCriteria.has(local)) filterActive = true;
    if (path.length === 3 && path[1] === 'sheetData' && local === 'row') {
      const row = coordinate(attr(tag, 'r'), 1048576, previousRow + 1);
      previousRow = row;
      if (selected && (row < selected.firstRow || row > selected.lastRow)) return;
      const height = attr(tag, 'ht'), zero = height !== undefined && Number(height) === 0;
      if (!enabled(attr(tag, 'hidden')) && !zero) return;
      replace(start, end, officeOpenTag(tag, { hidden: '0', ...(zero ? { ht: defaultHeight, customHeight: '1' } : {}) }));
      revealedRowRecords++;
    }
    if (path.length === 3 && path[1] === 'cols' && local === 'col') {
      const low = coordinate(attr(tag, 'min'), 16384), high = coordinate(attr(tag, 'max'), 16384);
      if (high < low) xlsxCorrupt('Worksheet column span is malformed.');
      const from = selected ? Math.max(low, selected.firstCol) : low;
      const to = selected ? Math.min(high, selected.lastCol) : high;
      const width = attr(tag, 'width'), zero = width !== undefined && Number(width) === 0;
      if (from > to || !enabled(attr(tag, 'hidden')) && !zero) return;
      const span = (min: number, max: number, changes: Record<string, string> = {}) => officeOpenTag({ ...tag, isSelfClosing: true }, { min: String(min), max: String(max), ...changes });
      const middle = span(from, to, { hidden: '0', ...(zero ? { width: defaultWidth, customWidth: '1' } : {}) });
      columnEdit = { start, replacement: `${low < from ? span(low, from - 1) : ''}${middle}${to < high ? span(to + 1, high) : ''}` };
      revealedColumnSpans++;
    }
  }, signal);
  const hiddenSheetRevealed = sheet.state !== 'visible';
  const replacements = new Map<string, Buffer>();
  if (worksheet) replacements.set(sheetPart, worksheet);
  if (worksheet || hiddenSheetRevealed) {
    path.length = 0;
    let hasBookViews = false, views = 0, sheetIndex = 0;
    const workbook = await editOfficeXml(archive, mainPart, budget, (event, token, replace) => {
      const { tag, start, end } = token;
      const view = () => `<${editedName(token, 'workbookView')} activeTab="${sheet.order - 1}"/>`;
      if (event === 'close') {
        if (path.length === 2 && path[1] === 'bookViews' && !views) {
          if (tag.isSelfClosing) replace(start, end, `${officeOpenTag({ ...tag, isSelfClosing: false }, {})}${view()}</${tag.name}>`);
          else replace(start, start, view());
        }
        path.pop();
        return;
      }
      const local = isSpreadsheetNamespace(tag.uri) ? tag.local : '';
      path.push(local);
      if (path.length === 2 && local === 'bookViews') hasBookViews = true;
      if (path.length === 3 && path[1] === 'bookViews' && local === 'workbookView') {
        views++;
        replace(start, end, officeOpenTag(tag, { activeTab: String(sheet.order - 1) }));
      }
      if (path.length === 2 && local === 'sheets' && !hasBookViews) {
        replace(start, start, `<bookViews xmlns="${tag.uri}"><workbookView activeTab="${sheet.order - 1}"/></bookViews>`);
      }
      if (path.length === 3 && path[1] === 'sheets' && local === 'sheet' && ++sheetIndex === sheet.order && hiddenSheetRevealed) {
        replace(start, end, officeOpenTag(tag, { state: 'visible' }));
      }
    }, signal);
    if (workbook) replacements.set(archive.physicalName(mainPart)!, workbook);
  }
  return { replacements, preparation: { schema: WORKSHEET_REVEAL_SCHEMA, hiddenSheetRevealed,
    revealedRowRecords, revealedColumnSpans, defaultRowsHidden, defaultColumnsHidden, worksheetFilterRemoved } };
}
