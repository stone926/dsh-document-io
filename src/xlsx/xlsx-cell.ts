import type { CellValue, WorkbookCell } from '../grid-types.js';
import { decodeSymbol, hasPua, isPuaCode, symbolMarker, UNKNOWN_SYMBOL, type SymbolEvidence } from '../font/symbol-maps.js';
import { xlsxCorrupt } from './xlsx-budget.js';
import { excelDateFormat, normalizeExcelDate, validIsoDate } from './xlsx-cell-date.js';
import type { ExcelDateSystem } from './xlsx-cell-date.js';
import { attr, decodeSpreadsheetText } from './xlsx-xml.js';
import type { SpreadsheetTextRun, XlsxXmlTag } from './xlsx-xml.js';

export type SharedStringEntry = string | { value: string; runs: readonly SpreadsheetTextRun[] };
type ValueKind = 'blank' | 'string' | 'boolean' | 'date' | 'error' | 'number';
interface ParsedValue { kind: ValueKind; value?: string | boolean; runs?: readonly SpreadsheetTextRun[] }
type NumericEncoding = 'decimal-lexeme' | 'ieee754' | 'rk';
interface CellCache extends CellValue { numericEncoding?: NumericEncoding }

export interface XlsxCell extends WorkbookCell {
  sheet: string;
  hiddenRow: boolean;
  hiddenColumn: boolean;
  cached?: CellCache;
  symbolMappings?: SymbolEvidence[];
  unresolvedSymbols?: SymbolEvidence[];
  formulaMetadata?: Record<string, string>;
  formulaAnchor?: string;
  formulaCoverage?: string;
  metadataReferences?: Record<string, string>;
  metadataCoverage?: string;
  numericEncoding?: NumericEncoding;
  binary?: { stream: string; offset: number; type: number; xf: number; formulaTokens?: string };
  dateWarning?: string;
  mergeAnchor?: string;
  mergeWarning?: string;
}

export interface XlsxCellRecord {
  tag: XlsxXmlTag;
  cache?: { text?: string };
  inline?: string;
  inlineRuns?: readonly SpreadsheetTextRun[];
  formula?: { text?: string; attributes: Record<string, string> };
}

function decodeWorkbookString(value: string, runs: readonly SpreadsheetTextRun[] | undefined, cellFont: string | undefined, origin: string): {
  text: string; mappings: SymbolEvidence[]; unresolved: SymbolEvidence[];
} | undefined {
  if (!hasPua(value)) return undefined;
  const segments = runs ?? [{ text: value, font: cellFont }];
  const pieces: string[] = [];
  const mappings: SymbolEvidence[] = [];
  const unresolved: SymbolEvidence[] = [];
  let scalarIndex = 0;
  let changed = false;
  for (const segment of segments) {
    const font = segment.font ?? cellFont;
    for (const scalar of segment.text) {
      const code = scalar.codePointAt(0)!;
      if (isPuaCode(code)) {
        const marker = symbolMarker(code);
        const sourceCodepoint = marker.slice(1, -1);
        const [decoded, evidence] = decodeSymbol(font, sourceCodepoint.slice(2));
        if (origin === 'normalized-file' && evidence.recovery) evidence.recovery = { ...evidence.recovery, sourceLayer: 'normalized' };
        if (decoded === undefined) {
          changed = true;
          pieces.push(UNKNOWN_SYMBOL);
          unresolved.push({ scalarIndex, sourceCodepoint, marker, ...evidence });
        } else if (decoded !== scalar) {
          changed = true;
          pieces.push(decoded);
          mappings.push({ scalarIndex, sourceCodepoint, decoded, ...evidence });
        } else {
          pieces.push(scalar);
        }
      } else {
        pieces.push(scalar);
      }
      scalarIndex++;
    }
  }
  return changed ? { text: pieces.join(''), mappings, unresolved } : undefined;
}

export function xmlInteger(value: string): number {
  const normalized = value.trim();
  if (!/^[+-]?\d+$/.test(normalized)) return NaN;
  const number = Number(normalized);
  return Number.isSafeInteger(number) ? number : NaN;
}

function parseValue(type: string, text: string | undefined, inlineRuns: readonly SpreadsheetTextRun[] | undefined,
  strings: readonly SharedStringEntry[], formula: boolean): ParsedValue {
  if (type === 'str' || type === 'inlineStr') return { kind: 'string', value: text ?? '', ...(inlineRuns && { runs: inlineRuns }) };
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
      const entry = strings[index]!;
      return typeof entry === 'string' ? { kind, value: entry } : { kind, value: entry.value, runs: entry.runs };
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

export function worksheetCellReader(strings: readonly SharedStringEntry[], formats: readonly (string | undefined)[],
  system: ExcelDateSystem, sheet: string, origin: string, fontNames: readonly (string | undefined)[] = [],
  fillColors: readonly (string | undefined)[] = []) {
  const decode = savedCellReader(strings, formats, system, sheet, origin, fontNames, fillColors);
  return (address: string, hidden: boolean, record: XlsxCellRecord): XlsxCell => {
    const { tag, cache, formula } = record;
    const type = attr(tag, 't') ?? 'n';
    const raw = type === 'inlineStr' ? record.inline ?? ''
      : type === 'str' && cache?.text !== undefined ? decodeSpreadsheetText(cache.text) : cache?.text;
    const style = xmlInteger(attr(tag, 's') ?? '0');
    return decode(address, hidden, { type, raw, style, cache: !!cache, formula, inlineRuns: record.inlineRuns,
      cm: attr(tag, 'cm'), vm: attr(tag, 'vm') });
  };
}

interface SavedRecord {
  type: string;
  raw?: string;
  style: number;
  cache: boolean;
  formula?: XlsxCellRecord['formula'];
  inlineRuns?: readonly SpreadsheetTextRun[];
  cm?: string;
  vm?: string;
  encoding?: NumericEncoding;
}

// Both workbook encodings preserve the original value, the formula's saved
// result and any reading-only date or symbol interpretation separately.
export function savedCellReader(strings: readonly SharedStringEntry[], formats: readonly (string | undefined)[],
  system: ExcelDateSystem, sheet: string, origin: string, fontNames: readonly (string | undefined)[] = [],
  fillColors: readonly (string | undefined)[] = []) {
  const dateFormats = new Map<string, ReturnType<typeof excelDateFormat>>();
  return (address: string, hidden: boolean, record: SavedRecord): XlsxCell => {
    const { type, raw, style, formula, cache, cm, vm, encoding = 'decimal-lexeme' } = record;
    const { kind, value, runs } = parseValue(type, raw, record.inlineRuns, strings, Boolean(formula));
    if (!(style === 0 || style > 0 && style < formats.length)) xlsxCorrupt('Cell style index is invalid.');
    const numberFormat = formats[style] ?? 'General';
    const cellFont = fontNames[style];
    const cellFill = fillColors[style];
    const decoded = kind === 'string' && typeof value === 'string' ? decodeWorkbookString(value, runs, cellFont, origin) : undefined;
    const cell: XlsxCell = { sheet, address, kind, numberFormat, hiddenRow: hidden, hiddenColumn: false, ...(cellFill ? { fill: cellFill } : {}) };
    if (decoded) {
      if (decoded.mappings.length) cell.symbolMappings = decoded.mappings;
      if (decoded.unresolved.length) cell.unresolvedSymbols = decoded.unresolved;
    }
    if (cm !== undefined || vm !== undefined) {
      cell.metadataReferences = { ...(cm !== undefined && { cm }), ...(vm !== undefined && { vm }) };
      cell.metadataCoverage = 'saved-reference; dynamic-array-metadata-not-expanded';
    }
    if (kind === 'number' && typeof value === 'string') {
      cell.rawNumericText = value;
      cell.numericEncoding = encoding;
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
      if (decoded) cell.readingValue = decoded.text;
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
    if (status === 'present' || status === 'error' || status === 'empty-result') {
      cell.cached.value = value ?? '';
      if (decoded) cell.cached.readingValue = decoded.text;
    }
    if (cell.normalizedValue !== undefined) cell.cached.normalizedValue = cell.normalizedValue;
    if (cell.rawNumericText !== undefined) {
      cell.cached.rawNumericText = cell.rawNumericText;
      cell.cached.numericEncoding = encoding;
    }
    return cell;
  };
}
