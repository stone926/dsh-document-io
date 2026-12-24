import { cellPicture, worksheetImageMarker, type SheetImage } from './xlsx/worksheet-images.js';
import { DocumentError } from './errors.js';
import type { CellValue, WorkbookCell } from './grid-types.js';

const segmentation = new Intl.Segmenter('und', { granularity: 'grapheme' });
const unsupported = /[\u007f-\u009f\u061c\u200e\u200f\u2028-\u202e\u2066-\u2069\uFEFF\uFFF9-\uFFFB\u{E0000}-\u{E007F}]/gu;
const errorCode = /^#[A-Z0-9\/_]+[!?]?$/u;
const numberLexeme = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u;
const isoDate = /^(?:\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}:\d{2}(?:\.\d+)?Z?)?|\d{2}:\d{2}:\d{2}(?:\.\d+)?)$/u;

export function quoteCell(raw: string): string {
  return JSON.stringify(raw).replace(unsupported, character =>
    character.split('').map(unit => `\\u${unit.charCodeAt(0).toString(16).padStart(4, '0')}`).join(''));
}

export interface AtomicTextRange { start: number; end: number }
interface VariablePiece { raw: string; render(raw: string): string; atomic?: readonly AtomicTextRange[]; previewLimit?: number }
type TokenPiece = string | VariablePiece;
interface TokenGroup { whole: readonly TokenPiece[]; elided: string }
type TokenPart = TokenPiece | TokenGroup;
const piece = (raw: string, render: (raw: string) => string, atomic?: readonly AtomicTextRange[]): VariablePiece =>
  ({ raw, render, atomic });
const group = (elided: string, ...whole: TokenPiece[]): TokenGroup => ({ whole, elided });
const isGroup = (part: TokenPart): part is TokenGroup => typeof part === 'object' && 'whole' in part;
const printPiece = (part: TokenPiece) => typeof part === 'string' ? part : part.render(part.raw);
function printable(parts: readonly TokenPiece[]) {
  let text = '';
  for (const part of parts) text += printPiece(part);
  return text;
}
const rawLength = (parts: readonly TokenPiece[]) =>
  parts.reduce((total, part) => total + (typeof part === 'string' ? 0 : part.raw.length), 0);

function cutOffsets(part: VariablePiece, max: number) {
  const offsets: number[] = [];
  let atomic = 0;
  for (const { index, segment } of segmentation.segment(part.raw)) {
    const end = index + segment.length;
    if (end > max) break;
    while (part.atomic?.[atomic] && part.atomic[atomic]!.end <= end) atomic++;
    const range = part.atomic?.[atomic];
    if (!range || range.start >= end) offsets.push(end);
  }
  return offsets;
}

function boundedToken(parts: readonly TokenPart[], max: number, path: string) {
  let full = '';
  let limited = false;
  for (const part of parts) {
    if (typeof part === 'object' && !isGroup(part) && part.previewLimit !== undefined && part.raw.length > part.previewLimit) {
      limited = true;
      break;
    }
    full += isGroup(part) ? printable(part.whole) : printPiece(part);
    if (full.length > max) break;
  }
  if (!limited && full.length <= max) return { text: full, cut: false, omitted: 0 };
  const kept = new Map<VariablePiece, number>();
  const whole = new Set<TokenGroup>();
  const compose = () => {
    let omitted = 0;
    const body = parts.map(part => {
      if (typeof part === 'string') return part;
      if (isGroup(part)) {
        if (whole.has(part)) return printable(part.whole);
        omitted += rawLength(part.whole);
        return part.elided;
      }
      const length = kept.get(part) ?? 0;
      omitted += part.raw.length - length;
      return length === part.raw.length ? part.render(part.raw) : `${part.render(part.raw.slice(0, length))}…`;
    }).join('');
    return { text: `${body}[+${omitted} chars ${path}]`, omitted };
  };
  const fits = () => compose().text.length <= max;
  for (const part of parts) {
    if (!isGroup(part)) continue;
    whole.add(part);
    if (!fits()) whole.delete(part);
  }
  for (const part of parts) {
    if (typeof part === 'string' || isGroup(part)) continue;
    const offsets = cutOffsets(part, Math.min(max, part.previewLimit ?? max));
    let low = 0, high = offsets.length;
    while (low < high) {
      const middle = (low + high + 1) >> 1;
      kept.set(part, offsets[middle - 1]!);
      if (fits()) low = middle;
      else high = middle - 1;
    }
    kept.set(part, low ? offsets[low - 1]! : 0);
    if (kept.get(part)! < part.raw.length) break;
  }
  const { text, omitted } = compose();
  if (text.length > max) {
    throw new DocumentError('DOCUMENT_TOO_LARGE', 'A cell record and its full-value path exceed the cell budget.',
      { stage: 'project-grid', reason: 'grid-budget-exceeded' });
  }
  return { text, cut: true, omitted };
}

const rawValue = (value: unknown) => typeof value === 'string' ? value : JSON.stringify(value) ?? '';
const numberToken = (raw: string) => numberLexeme.test(raw) ? raw : `number(${quoteCell(raw)})`;
const errorToken = (raw: string) => errorCode.test(raw) ? raw : `error(${quoteCell(raw)})`;
const dateToken = (raw: string) => isoDate.test(raw) ? raw : `date(${quoteCell(raw)})`;
const fallbackDateToken = (raw: string) => `date(${numberLexeme.test(raw) ? raw : quoteCell(raw)})`;

export function formatHasTime(format: unknown): boolean {
  if (typeof format !== 'string') return true;
  const tokens = format.replace(/"[^"]*"|\\.|_.|\*.|\[(?![hms]+\])[^\]]*\]/gi, '');
  return /[hs]|am\/pm|a\/p/i.test(tokens);
}

function typedValue(cell: CellValue, numberFormat?: string, stripMidnight = false): TokenPiece {
  const value = rawValue(cell.value);
  if (cell.kind === 'string') return piece(cell.readingValue ?? value, quoteCell);
  if (cell.kind === 'number') return piece(cell.rawNumericText ?? value, numberToken);
  if (cell.kind === 'boolean') return cell.value === true ? 'TRUE' : 'FALSE';
  if (cell.kind === 'error') return piece(value, errorToken);
  if (cell.kind === 'date') {
    const normalized = cell.normalizedValue ?? (cell.rawNumericText === undefined ? value : undefined);
    if (normalized === undefined) return piece(cell.rawNumericText ?? value, fallbackDateToken);
    const date = (!formatHasTime(numberFormat) || stripMidnight)
      ? normalized.replace(/T00:00:00(?:\.0+)?$/u, '')
      : normalized;
    return piece(date, dateToken);
  }
  const kind = /^[a-z][a-z0-9_-]*$/u.test(cell.kind ?? '') ? cell.kind : 'unknown';
  return piece(value, raw => `${kind}(${quoteCell(raw)})`);
}

function cachedValue(
  cell: CellValue | undefined,
  numberFormat: string | undefined,
  recalculated = false,
  stripMidnight = false,
): TokenPiece {
  switch (cell?.status) {
    case 'missing': return recalculated ? '?' : '';
    case 'empty-result': return '""';
    case 'error': return typedValue({ ...cell, kind: 'error' }, numberFormat, stripMidnight);
    case 'present': return typedValue(cell, numberFormat, stripMidnight);
    default: return '?';
  }
}

function formulaValue(raw: string) {
  const expression = `=${raw.replace(/^=/u, '') || '?'}`;
  const quoted = quoteCell(expression);
  return `{${quoted === `"${expression}"` && !/[\s}]/u.test(expression) ? expression : quoted}}`;
}

export function hasStoredValue(cell: WorkbookCell | undefined): cell is WorkbookCell {
  return !!cell && (cell.kind === 'formula' || cell.richImage !== undefined
    || cell.kind !== 'blank' && Object.hasOwn(cell, 'value')
    || typeof (cell.hyperlink?.target ?? cell.hyperlink?.location) === 'string');
}

export function hasMergedFollowerContent(cell: WorkbookCell | undefined): boolean {
  return hasStoredValue(cell)
    && !(cell.kind === 'string' && cell.value === '' && cell.richImage === undefined
      && typeof (cell.hyperlink?.target ?? cell.hyperlink?.location) !== 'string');
}

export function worksheetCellRecord(
  ref: string,
  cell: WorkbookCell,
  max: number,
  path: string,
  stripMidnight = false,
) {
  const parts: TokenPart[] = [cell.kind === 'missing' ? ref : `${ref}=`];
  const image = cellPicture(cell);
  if (image) {
    const marker = worksheetImageMarker(image, max - ref.length - 1);
    parts.push(marker);
  } else if (cell.kind === 'formula') {
    const cached = cachedValue(cell.cached ?? { status: 'missing' }, cell.numberFormat, false, stripMidnight);
    const current = cell.recalculated ? cachedValue(cell.recalculated, cell.numberFormat, true, stripMidnight) : cached;
    const kind = cell.formulaKind === 'array' && /^[A-Z0-9:$]+$/u.test(cell.formulaRange ?? '')
      ? `[array ${cell.formulaRange}]` : cell.formulaKind === 'data-table' ? '[data-table]' : '';
    parts.push(current, group(`{=…}${kind}`, piece(cell.formula ?? '', formulaValue), kind));
    if (cell.recalculated && printPiece(current) !== printPiece(cached)) {
      parts.push(group('[saved …]', '[saved ', cached || 'missing', ']'));
    }
  } else if (cell.kind !== 'missing') {
    parts.push(cell.kind === 'blank' ? '""' : typedValue(cell, cell.numberFormat, stripMidnight));
  }
  const target = cell.hyperlink?.target ?? cell.hyperlink?.location;
  if (typeof target === 'string') parts.push(group('[link …]', '[link ', piece(target, quoteCell), ']'));
  if (cell.comments?.length) {
    const text = cell.comments.map(comment => comment.author ? `${comment.author}: ${comment.text}` : comment.text).join('\n');
    const label = cell.comments.length === 1 ? 'comment' : 'comments';
    parts.push({ ...piece(text, raw => `[${label} ${quoteCell(raw)}]`), previewLimit: 120 });
  }
  return boundedToken(parts, max, path);
}

export function tableCellRecord(ref: string, value: string, max: number, path: string, atomic?: readonly AtomicTextRange[]) {
  return quotedTextRecord(`${ref}=`, value, max, path, atomic);
}

export function quotedTextRecord(prefix: string, value: string, max: number, path: string, atomic?: readonly AtomicTextRange[]) {
  return boundedToken([prefix, piece(value, quoteCell, atomic)], max, path);
}

export interface PortableWorksheetCell {
  text: string;
  image?: SheetImage;
  formula?: string;
  cached?: string;
  hyperlink?: string;
  comments?: readonly { author?: string; text: string }[];
  fill?: string;
}

function portableDateText(cell: CellValue, numberFormat?: string): string {
  const normalized = cell.normalizedValue ?? (cell.rawNumericText === undefined ? rawValue(cell.value) : undefined);
  if (normalized === undefined) return cell.rawNumericText ?? rawValue(cell.value);
  return !formatHasTime(numberFormat) ? normalized.replace(/T00:00:00(?:\.0+)?$/u, '') : normalized;
}

function portableScalar(cell: CellValue | undefined, numberFormat?: string): string {
  if (!cell) return '';
  if (cell.kind === 'string') return cell.readingValue ?? rawValue(cell.value);
  if (cell.kind === 'boolean') return cell.value === true ? 'TRUE' : 'FALSE';
  if (cell.kind === 'date') return portableDateText(cell, numberFormat);
  return cell.rawNumericText ?? rawValue(cell.value);
}

function portableCachedText(cell: CellValue | undefined, numberFormat?: string): string | undefined {
  if (!cell || cell.status === 'missing') return undefined;
  if (cell.status === 'empty-result') return '';
  if (cell.status === 'error') return rawValue(cell.value);
  if (cell.status === 'present') return portableScalar(cell, numberFormat);
  return undefined;
}

export function worksheetCellPortable(cell: WorkbookCell | undefined): PortableWorksheetCell {
  if (!cell) return { text: '' };
  const target = cell.hyperlink?.target ?? cell.hyperlink?.location;
  const hyperlink = typeof target === 'string' ? target : undefined;
  const comments = cell.comments?.length ? cell.comments : undefined;
  const image = cellPicture(cell);
  if (image) return { text: worksheetImageMarker(image), image, ...(hyperlink && { hyperlink }), ...(comments && { comments }) };
  const fill = cell.fill && /^#[0-9a-f]{6}$/iu.test(cell.fill) ? cell.fill : undefined;
  if (cell.kind === 'formula') {
    const formula = cell.formula === undefined ? undefined : `=${cell.formula.replace(/^=/u, '')}`;
    const cached = portableCachedText(cell.recalculated ?? cell.cached, cell.numberFormat);
    const text = formula !== undefined && cached !== undefined && cached !== ''
      ? `${cached} (${formula})` : formula ?? cached ?? '';
    return { text, ...(formula !== undefined && { formula }), ...(cached !== undefined && { cached }),
      ...(hyperlink !== undefined && { hyperlink }), ...(comments && { comments }), ...(fill && { fill }) };
  }
  const text = cell.kind === 'missing' || cell.kind === 'blank' || !Object.hasOwn(cell, 'value')
    ? '' : portableScalar(cell, cell.numberFormat);
  return { text, ...(hyperlink !== undefined && { hyperlink }), ...(comments && { comments }), ...(fill && { fill }) };
}

export function worksheetPortableValue(cell: WorkbookCell | undefined): string {
  return worksheetCellPortable(cell).text;
}
