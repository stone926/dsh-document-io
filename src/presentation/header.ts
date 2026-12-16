import type { DocioTextValue, ReadingLine, ReadingNote } from '../read-window-types.js';
import { needsWordLayoutNote } from '../word/word-image-routes.js';
import { conversionField } from './disclosed.js';
import type { SourceChangeNotice, SourceDto } from '../resource-types.js';
import { contentModeFromRoute, isResourceRoute, resourceUri, splitRouteBases, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import { codePointLength, escapeLine, quote, truncate } from './escape.js';
import { isDocumentFormat, isEbook, isPresentation, isWord, isWorkbook } from '../document-formats.js';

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
  const root = value.root.endsWith('/') ? value.root.slice(0, -1) : value.root;
  return escapeLine(root);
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
  return (sourceBasis === 'recalculated' && isWorkbook(value.source.format))
    || (sourceBasis === 'binary' && isWord(value.source.format));
}

export function hiddenNotice(value: Pick<HeaderValue, 'route' | 'facts' | 'documentDisclosure'>): string | undefined {
  if (!value.facts.hiddenSummary || value.documentDisclosure === 'compact') return undefined;
  if (contentModeFromRoute(value.route) !== 'visible') return undefined;
  return `(Hidden: ${escapeLine(truncate(value.facts.hiddenSummary, 200))} — pass content="hidden" or content="all")`;
}

export function resourcePart(value: ReadingRoute): string | undefined {
  if (value.route === VERSION_HISTORY_ROUTE) return 'version history';
  const mode = contentModeFromRoute(value.route);
  const modeTag = mode === 'hidden' ? 'hidden content' : mode === 'all' ? 'all content' : undefined;
  const part = value.part;
  if (!part) {
    if (isRootReading(value)) return undefined;
    if (modeTag && splitRouteBases(value.route).rest === ROOT_READING) {
      const { sourceBasis } = splitRouteBases(value.route);
      return sourceBasis ? `${sourceBasis} ${modeTag}` : modeTag;
    }
    return resourceRoute(value.route);
  }
  const label = part.label === undefined ? '' : ` ${quote(part.label, 60)}`;
  const visibility = part.kind === 'sheet' && part.visibility ? ` [${part.visibility}]` : '';
  const total = part.total === undefined ? '' : ` of ${part.total}`;
  const modeSuffix = modeTag ? `, ${modeTag}` : '';
  if (part.kind === 'sheet' && part.range) {
    const range = /^[A-Z]+[1-9]\d*(?::[A-Z]+[1-9]\d*)?$/u.test(part.range) ? part.range : quote(part.range, 60);
    return `sheet ${part.index}${total}${label}${visibility} range ${range}${modeSuffix}`;
  }
  return `${part.kind} ${part.index}${total}${part.kind === 'sheet' ? label + visibility : ''}${modeSuffix}`;
}

export function resourceRoute(route: string): string {
  return isResourceRoute(route) ? route : quote(route, 60);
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

function documentNoun(format: string): string {
  if (isEbook(format)) {
    return 'book';
  }
  return isWorkbook(format) ? 'workbook' : 'document';
}

export function renderHeader(
  value: HeaderValue,
  notes: readonly ReadingNote[] = [],
  viewPart?: string,
): string {
  const format = value.source.format;
  const compactDocument = value.documentDisclosure === 'compact';
  const fields = [
    `${isDocumentFormat(format) ? format : quote(format, 60)} ${documentNoun(format)}`,
  ];
  const facts = value.facts;
  if (facts.converted && !value.documentDisclosure) {
    fields.push(conversionField(facts.converted));
  }
  const part = resourcePart(value) ?? (compactDocument ? undefined : rootPart(value));
  if (part) {
    fields.push(part);
  }
  if (needsWordLayoutNote(value.route, value.lines?.[0])) fields.push(WORD_LAYOUT_FIELD);
  if (viewPart) {
    fields.push(viewPart);
  }
  if (!compactDocument) {
    if (facts.visualOnlyObjectCount) {
      if (facts.uniqueVisualObjectCount && facts.uniqueVisualObjectCount < facts.visualOnlyObjectCount) {
        fields.push(`${facts.uniqueVisualObjectCount} unique visual asset${facts.uniqueVisualObjectCount === 1 ? '' : 's'} (${facts.visualOnlyObjectCount} inline occurrences) outside the text`);
      } else {
        fields.push(`${facts.visualOnlyObjectCount} visual object${facts.visualOnlyObjectCount === 1 ? '' : 's'} outside the text`);
      }
    }
    if (facts.drawingsNotExtracted) {
      fields.push(`${facts.drawingsNotExtracted} drawing${facts.drawingsNotExtracted === 1 ? '' : 's'} not extracted`);
    }
    if (facts.pagesWithoutText && !notes.some(note => note.code === 'PDF_NO_NATIVE_TEXT')) {
      fields.push(`${facts.pagesWithoutText} page${facts.pagesWithoutText === 1 ? '' : 's'} without text layer`);
    }
  }
  if (facts.recalculated) {
    fields.push('recalculated values');
  }
  if (!compactDocument) {
    const hasFact = facts.converted || facts.visualOnlyObjectCount || facts.drawingsNotExtracted
      || facts.pagesWithoutText || facts.recalculated;
    if (facts.quality === 'known-loss' && !hasFact && !notes.length) {
      fields.push('known losses in this reading');
    }
  }
  return `(${fields.join(', ')}; root ${displayResourceRoot(value)})`;
}
