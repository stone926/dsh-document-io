import type { CellValue, WorkbookCell } from './grid-types.js';
import { xlsxCorrupt } from './xlsx-budget.js';
import { excelDateFormat, normalizeExcelDate, validIsoDate } from './xlsx-cell-date.js';
import type { ExcelDateSystem } from './xlsx-cell-date.js';
import { attr, decodeSpreadsheetText } from './xlsx-xml.js';
import type { XlsxXmlTag } from './xlsx-xml.js';

type ValueKind = 'blank' | 'string' | 'boolean' | 'date' | 'error' | 'number';
interface ParsedValue { kind: ValueKind; value?: string | boolean }
interface CellCache extends CellValue { numericEncoding?: 'decimal-lexeme' }

export interface XlsxCell extends WorkbookCell {
  sheet: string;
  hiddenRow: boolean;
  hiddenColumn: boolean;
  cached?: CellCache;
  formulaMetadata?: Record<string, string>;
  formulaAnchor?: string;
  formulaCoverage?: string;
  metadataReferences?: Record<string, string>;
  metadataCoverage?: string;
  numericEncoding?: 'decimal-lexeme';
  dateWarning?: string;
  mergeAnchor?: string;
  mergeWarning?: string;
}

export interface XlsxCellRecord {
  tag: XlsxXmlTag;
  cache?: { text?: string };
  inline?: string;
  formula?: { text?: string; attributes: Record<string, string> };
}

export function xmlInteger(value: string): number {
  const normalized = value.trim();
  if (!/^[+-]?\d+$/.test(normalized)) return NaN;
  const number = Number(normalized);
  return Number.isSafeInteger(number) ? number : NaN;
}

function parseValue(type: string, text: string | undefined, strings: readonly string[], formula: boolean): ParsedValue {
  if (type === 'str' || type === 'inlineStr') return { kind: 'string', value: text ?? '' };
  const raw = text?.trim();
  if (type !== 's' && type !== 'b' && type !== 'e' && type !== 'd' && type !== 'n') {
    xlsxCorrupt('Unsupported cell type in workbook XML.');
  }
  const kind = ({ s: 'string', b: 'boolean', e: 'error', d: 'date', n: 'number' } as const)[type];
  if (!raw) return { kind: formula && text === undefined ? kind : 'blank' };
  switch (kind) {
    case 'string': {
      const index = xmlInteger(raw);
      if (!(index >= 0 && index < strings.length)) xlsxCorrupt('Shared string index is invalid.');
      return { kind, value: strings[index]! };
    }
    case 'boolean':
      if (raw !== '0' && raw !== '1') xlsxCorrupt('Boolean cell representation is invalid.');
      return { kind, value: raw === '1' };
    case 'date':
      if (!validIsoDate(raw)) xlsxCorrupt('ISO date cell representation is invalid.');
      break;
    case 'number':
      if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw)) {
        xlsxCorrupt('Numeric cell representation is invalid.');
      }
  }
  return { kind, value: raw };
}

function formulaKind(type: string): string {
  switch (type) {
    case 'normal': return 'ordinary';
    case 'array': case 'shared': return type;
    case 'dataTable': return 'data-table';
    default: return 'unknown';
  }
}

export function worksheetCellReader(strings: readonly string[], formats: readonly (string | undefined)[],
  system: ExcelDateSystem, sheet: string, origin: string) {
  const dateFormats = new Map<string, ReturnType<typeof excelDateFormat>>();
  return (address: string, hidden: boolean, record: XlsxCellRecord): XlsxCell => {
    const { tag, cache, formula } = record;
    const type = attr(tag, 't') ?? 'n';
    const raw = type === 'inlineStr' ? record.inline ?? ''
      : type === 'str' && cache?.text !== undefined ? decodeSpreadsheetText(cache.text) : cache?.text;
    const { kind, value } = parseValue(type, raw, strings, Boolean(formula));
    const style = xmlInteger(attr(tag, 's') ?? '0');
    if (!(style === 0 || style > 0 && style < formats.length)) xlsxCorrupt('Cell style index is invalid.');
    const numberFormat = formats[style] ?? 'General';
    const cell: XlsxCell = { sheet, address, kind, numberFormat, hiddenRow: hidden, hiddenColumn: false };
    const cm = attr(tag, 'cm'), vm = attr(tag, 'vm');
    if (cm !== undefined || vm !== undefined) {
      cell.metadataReferences = { ...(cm !== undefined && { cm }), ...(vm !== undefined && { vm }) };
      cell.metadataCoverage = 'saved-reference; dynamic-array-metadata-not-expanded';
    }
    if (kind === 'number' && typeof value === 'string') {
      cell.rawNumericText = value;
      cell.numericEncoding = 'decimal-lexeme';
      if (!dateFormats.has(numberFormat)) dateFormats.set(numberFormat, excelDateFormat(numberFormat));
      const format = dateFormats.get(numberFormat)?.(Number(value));
      if (format) {
        cell.kind = 'date';
        const normalized = normalizeExcelDate(value, system, format);
        if (normalized === undefined) cell.dateWarning = 'Date normalization unavailable; source numeric representation retained';
        else {
          cell.normalizedValue = normalized;
          const serial = Number(value);
          if (system === '1900' && serial >= 60 && serial < 61) {
            cell.dateWarning = 'Excel fictitious 1900-02-29; normalized value aliases 1900-02-28';
          }
        }
      }
    }
    if (!formula) {
      if (value !== undefined) cell.value = value;
      return cell;
    }
    const resultKind = cell.kind;
    const formulaType = formula.attributes.t ?? 'normal';
    cell.kind = 'formula';
    cell.formulaKind = formulaKind(formulaType);
    if (formula.text !== undefined) cell.formula = `=${formula.text}`;
    cell.formulaMetadata = formula.attributes;
    if (formulaType !== 'normal') cell.formulaCoverage = 'stored-anchor-or-follower; expansion-not-performed';
    const status = !cache ? 'missing' : raw === undefined ? type === 'str' ? 'empty-result' : 'unknown'
      : type === 'e' ? 'error' : 'present';
    cell.cached = { status, origin, freshness: 'unverified', kind: resultKind };
    if (status === 'present' || status === 'error' || status === 'empty-result') cell.cached.value = value ?? '';
    if (cell.normalizedValue !== undefined) cell.cached.normalizedValue = cell.normalizedValue;
    if (cell.rawNumericText !== undefined) {
      cell.cached.rawNumericText = cell.rawNumericText;
      cell.cached.numericEncoding = 'decimal-lexeme';
    }
    return cell;
  };
}
