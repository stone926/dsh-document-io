import type { DocioTextValue } from '../read-window-types.js';
import { isResourceRoute } from '../resource-uri.js';
import { escapeLine, quote } from './escape.js';
import { isDocumentFormat, isEbook, isPresentation, isWord, isWorkbook } from '../document-formats.js';

type HeaderValue = Pick<DocioTextValue, 'source' | 'part' | 'route' | 'facts' | 'root'>;

const ROOT_READING = 'reading.txt';
const WORD_BODY = 'body/reading.txt';
const WORD_DOCUMENT_READINGS = new Set(['review/reading.txt', 'binary/reading.txt', 'binary/body/reading.txt']);

type ReadingRoute = Pick<HeaderValue, 'source' | 'route' | 'part'>;

export function isRootReading(value: ReadingRoute): boolean {
  const word = isWord(value.source.format);
  return !value.part && (value.route === ROOT_READING || (word && value.route === WORD_BODY));
}

export function isDocumentReading(value: ReadingRoute): boolean {
  return isRootReading(value)
    || (!value.part && isWord(value.source.format) && WORD_DOCUMENT_READINGS.has(value.route));
}

export function resourcePart(value: ReadingRoute): string | undefined {
  const part = value.part;
  if (!part) {
    return isRootReading(value) ? undefined : resourceRoute(value.route);
  }
  const label = part.label === undefined ? '' : ` ${quote(part.label, 60)}`;
  if (part.kind === 'sheet' && part.range) {
    const range = /^[A-Z]+[1-9]\d*(?::[A-Z]+[1-9]\d*)?$/u.test(part.range) ? part.range : quote(part.range, 60);
    return `sheet${label || ` ${part.index}`} range ${range}`;
  }
  const total = part.total === undefined ? '' : ` of ${part.total}`;
  return `${part.kind} ${part.index}${total}${part.kind === 'sheet' ? label : ''}`;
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

export function renderHeader(value: HeaderValue, notesShown: boolean, viewPart?: string): string {
  const format = value.source.format;
  const fields = [
    `${isDocumentFormat(format) ? format : quote(format, 60)} ${documentNoun(format)}`,
  ];
  const part = resourcePart(value) ?? rootPart(value);
  if (part) {
    fields.push(part);
  }
  if (viewPart) {
    fields.push(viewPart);
  }
  const facts = value.facts;
  if (facts.converted) {
    fields.push(`read through a converted ${facts.converted.toUpperCase()} copy`);
  }
  if (facts.visualOnlyObjectCount) {
    fields.push(`${facts.visualOnlyObjectCount} visual object${facts.visualOnlyObjectCount === 1 ? '' : 's'} outside the text`);
  }
  if (facts.drawingsNotExtracted) {
    fields.push(`${facts.drawingsNotExtracted} drawing${facts.drawingsNotExtracted === 1 ? '' : 's'} not extracted`);
  }
  if (facts.pagesWithoutText) {
    fields.push(`${facts.pagesWithoutText} page${facts.pagesWithoutText === 1 ? '' : 's'} without text layer`);
  }
  if (facts.recalculated) {
    fields.push('recalculated values');
  }
  if (facts.documentNotesAtStart) {
    fields.push(`${facts.documentNotesAtStart} document note${facts.documentNotesAtStart === 1 ? '' : 's'} at offset=1`);
  }
  const hasFact = facts.converted || facts.visualOnlyObjectCount || facts.drawingsNotExtracted
    || facts.pagesWithoutText || facts.recalculated || facts.documentNotesAtStart;
  if (facts.quality === 'known-loss' && !hasFact && !notesShown) {
    fields.push('known losses in this reading');
  }
  const evidence = value.source.revisionRoot && value.source.revisionRoot !== value.root
    ? `; revision root ${escapeLine(value.source.revisionRoot)}` : '';
  return `(${fields.join(', ')}; resource root ${escapeLine(value.root)}${evidence})`;
}
