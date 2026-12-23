import type { DocioTextValue, ReadingFacts, ReadingLine, ReadingNote } from '../read-window-types.js';
import { needsWordLayoutNote } from '../word/word-image-routes.js';
import { conversionField } from './disclosed.js';
import type { SourceChangeNotice, SourceDto } from '../resource-types.js';
import { contentModeFromRoute, displayRoute, isResourceRoute, resourceUri, splitRouteBases, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import { codePointLength, escapeLine, quote, truncate } from './escape.js';
import { documentFormat, isDocumentFormat, isEbook, isPresentation, isWorkbook } from '../document-formats.js';

export const WORD_LAYOUT_FIELD = 'derived Office layout, source-object mapping unknown';
export const SOURCE_CHANGE_NOTE = '(Note: The document content has changed)';

export function sourceChangeNotes(value: SourceChangeNotice & { source: SourceDto }): string[] {
  const notes: string[] = [];
  if (value.sourceChanged) {
    notes.push(SOURCE_CHANGE_NOTE);
    if (value.versionHistoryHelp) {
      const history = quote(resourceUri(value.source.mount, VERSION_HISTORY_ROUTE));
      const help = codePointLength(history) <= 160
        ? `(List versions with file_path=${history}. Append /N to that URI to read version N)`
        : '(List versions by reading the displayed URI through /versions. Use /versions/N to read version N)';
      notes.push(help);
    }
  }
  if (value.sheetReorderedNote) {
    notes.push(`(Note: ${escapeLine(truncate(value.sheetReorderedNote, 240))})`);
  }
  return notes;
}

type HeaderValue = Pick<DocioTextValue, 'source' | 'part' | 'route' | 'facts' | 'root' | 'documentDisclosure'>
  & { lines?: readonly (ReadingLine | string)[] };

export function displayResourceRoot(value: Pick<HeaderValue, 'source' | 'root'>): string {
  const { mount, version, versionRoot } = value.source;
  return escapeLine(versionRoot ?? (version ? resourceUri(mount, '', version) : value.root.replace(/\/$/u, '')));
}

const ROOT_READING = 'reading.txt';

type ReadingRoute = Pick<HeaderValue, 'source' | 'route' | 'part'>;

export function isRootReading(value: ReadingRoute): boolean {
  return !value.part && value.route === ROOT_READING;
}

export function isDocumentReading(value: ReadingRoute): boolean {
  if (value.part) return false;
  const { sourceBasis, rest } = splitRouteBases(value.route);
  if (rest !== ROOT_READING) return false;
  if (!sourceBasis) return true;
  return sourceBasis === 'recalculated' && isWorkbook(value.source.format);
}

export function hiddenNotice(value: Pick<HeaderValue, 'route' | 'facts' | 'documentDisclosure'>): string | undefined {
  if (!value.facts.hiddenSummary || value.documentDisclosure === 'compact') return undefined;
  if (contentModeFromRoute(value.route) !== 'visible') return undefined;
  return `(Hidden: ${escapeLine(truncate(value.facts.hiddenSummary, 200))} · content="hidden")`;
}

export function resourcePart(value: ReadingRoute & Pick<HeaderValue, 'lines'>): string | undefined {
  if (value.route === VERSION_HISTORY_ROUTE) return VERSION_HISTORY_ROUTE;
  if (value.route === ROOT_READING) return;
  const { part } = value;
  const first = value.lines?.[0];
  if (part?.kind === 'sheet' && !part.range && first && typeof first !== 'string'
    && first.number === 1 && first.marker === 'sheet') return resourceRoute(value.route);
  const title = part?.kind === 'sheet' && part.label ? ' ' + quote(part.label, 60) : '';
  const state = part?.kind === 'sheet' && part.visibility ? ' [' + part.visibility + ']' : '';
  return resourceRoute(value.route) + title + state;
}

export function resourceRoute(route: string): string {
  return isResourceRoute(route) ? displayRoute(route) : quote(route, 60);
}

function rootPart(value: HeaderValue): string | undefined {
  if (value.facts.unitTotal === undefined) {
    return undefined;
  }
  const format = value.source.format;
  const unit = format === 'pdf' ? 'page'
    : isWorkbook(format) ? 'sheet'
    : isEbook(format) ? 'section'
    : isPresentation(format) ? 'slide'
    : undefined;
  const count = value.facts.unitTotal;
  return unit ? `${count} ${unit}${count === 1 ? '' : 's'}` : undefined;
}

export function baseHeader(source: SourceDto, part?: string, fields: readonly string[] = [], facts?: ReadingFacts): string {
  const base = resourceUri(source.mount, '', part === VERSION_HISTORY_ROUTE ? undefined : source.version);
  const format = isDocumentFormat(source.format) ? source.format : quote(source.format, 60);
  const head = showsSourceFormat(source, part, facts) ? format + (part ? ' ' + part : '') : part;
  const segments = [head, ...fields].filter((segment): segment is string => !!segment);
  return '(Base ' + escapeLine(base) + (segments.length ? ' · ' + segments.join(' · ') : '') + ')';
}

// The format word repeats the filename suffix. It stays visible when the
// suffix cannot be trusted (missing, unknown, or naming another format) or
// when the reading itself is derived from the named file.
export function showsSourceFormat(source: SourceDto, part?: string, facts?: ReadingFacts): boolean {
  return documentFormat(source.displayPath) !== source.format
    || Boolean(facts?.converted || facts?.recalculated)
    || part === VERSION_HISTORY_ROUTE;
}

export function hasConvertedFormulaNote(notes: readonly ReadingNote[]): boolean {
  return notes.some(n => n.code.startsWith('WORKBOOK_FORMULA_') && n.params?.converted === true && n.params?.recalculated !== true);
}

export function renderHeader(
  value: HeaderValue,
  notes: readonly ReadingNote[] = [],
  viewPart?: string,
): string {
  const compactDocument = value.documentDisclosure === 'compact';
  const fields: string[] = [];
  const facts = value.facts;
  const part = resourcePart(value);
  if (viewPart) fields.push(viewPart);
  if (!part && !compactDocument) {
    const extent = rootPart(value);
    if (extent) fields.push(extent);
  }
  if (facts.converted && !hasConvertedFormulaNote(notes)) {
    fields.push(conversionField(facts.converted));
  }
  if (needsWordLayoutNote(value.route, value.lines?.[0])) fields.push(WORD_LAYOUT_FIELD);
  if (!compactDocument && !part) {
    if (facts.visualOnlyObjectCount) {
      if (facts.uniqueVisualObjectCount && facts.uniqueVisualObjectCount < facts.visualOnlyObjectCount) {
        fields.push(`${facts.uniqueVisualObjectCount} unique visual asset${facts.uniqueVisualObjectCount === 1 ? '' : 's'} (${facts.visualOnlyObjectCount} inline occurrences) outside the text`);
      } else {
        fields.push(`${facts.visualOnlyObjectCount} visual object${facts.visualOnlyObjectCount === 1 ? '' : 's'} outside the text`);
      }
    }
    if (facts.drawingsNotExtracted) {
      fields.push(`${facts.drawingsNotExtracted} drawing${facts.drawingsNotExtracted === 1 ? '' : 's'} partially represented`);
    }
    if (facts.pagesWithoutText && !notes.some(note => note.code === 'PDF_NO_NATIVE_TEXT')) {
      fields.push(`${facts.pagesWithoutText} page${facts.pagesWithoutText === 1 ? '' : 's'} without text layer`);
    }
  }
  if (facts.recalculated && !part?.startsWith('recalculated') && !notes.some(note => note.code.startsWith('WORKBOOK_FORMULA_'))) {
    fields.push('recalculated');
  }
  return baseHeader(value.source, part, fields, facts);
}
