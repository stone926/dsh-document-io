import { DocumentError } from '../errors.js';
import { numberedLineBytes } from '../reading-facts.js';
export { numberedLineBytes } from '../reading-facts.js';
import type { DocioTextValue, ReadingLine } from '../read-window-types.js';
import { codePointLength, escapeLine, quote } from './escape.js';
import { footerLimit, renderFooter } from './footer.js';
import { displayResourceRoot, hiddenNotice, isDocumentReading, isRootReading, renderHeader, sourceChangeNotes } from './header.js';
import { renderNotes } from './notes.js';
import { repetitionHeading, validRepetitions } from './repetitions.js';
import { renderExplore, renderRelated } from './related.js';

const PREAMBLE_LIMIT = 1024;
const MERGE_LIMIT = 8;
const MERGE_BYTES = 512;
const MERGE_RECORD = new RegExp(
  '^(?:'
  + '(?:[A-Z]+[1-9]\\d*(?::[A-Z]+[1-9]\\d*)?|r[1-9]\\d*c[1-9]\\d*(?::r[1-9]\\d*c[1-9]\\d*)?)="(?:[^"\\\\\\r\\n]|\\\\.)*"'
  + '|[A-Z]+[1-9]\\d*:[A-Z]+[1-9]\\d* \\(anchor [A-Z]+[1-9]\\d* outside selection\\)'
  + ')$',
  'u',
);
const CONTENT_LINE = /^\(.*\)$/u;
const GROUP_SEPARATOR = '--';

export function escapeReadingLine(line: ReadingLine): ReadingLine {
  return { number: line.number, text: escapeLine(line.text, { keepTab: true, embedded: true }) };
}

export function numberedLine(line: ReadingLine, selected = true): string {
  return `${line.number}${selected ? ':' : '-'} ${escapeLine(line.text, { keepTab: true, embedded: true })}`;
}

export function linePrefixBytes(lines: readonly ReadingLine[]): number[] {
  const prefix = [0];
  for (const line of lines) {
    prefix.push(prefix.at(-1)! + numberedLineBytes(line));
  }
  return prefix;
}

export function fitPrefix(prefix: readonly number[], bytes: number): number {
  let first = 0;
  let last = prefix.length - 1;
  while (first < last) {
    const middle = Math.ceil((first + last) / 2);
    if (prefix[middle]! <= bytes) {
      first = middle;
    } else {
      last = middle - 1;
    }
  }
  return first;
}

function mergeRecord(merge: string): string {
  const safe = escapeLine(merge);
  return MERGE_RECORD.test(safe) ? safe : quote(merge, 60);
}

export function selectMerges(merges: readonly string[] | undefined): string[] {
  const selected: string[] = [];
  let width = Buffer.byteLength('(Merged from above: )');
  for (const merge of merges?.slice(0, MERGE_LIMIT) ?? []) {
    const recordWidth = Buffer.byteLength(mergeRecord(merge)) + (selected.length ? 1 : 0);
    if (width + recordWidth > MERGE_BYTES) {
      break;
    }
    selected.push(merge);
    width += recordWidth;
  }
  return selected;
}

export function renderMerges(merges: readonly string[] | undefined): string | undefined {
  const records = selectMerges(merges).map(mergeRecord);
  return records.length ? `(Merged from above: ${records.join(' ')})` : undefined;
}

export interface Envelope {
  preamble: string[];
  preambleLimit: number;
  context: string[];
  footer: string;
  footerResourceUri?: string;
  footerFind?: string;
}

export function readingPreamble(value: Pick<DocioTextValue, 'root' | 'source' | 'sourceChanged' | 'versionHistoryHelp' | 'sheetReorderedNote'>) {
  const changes = sourceChangeNotes(value);
  const changeLength = changes.reduce((size, line) => size + 1 + codePointLength(line), 0);
  const limit = PREAMBLE_LIMIT + codePointLength(displayResourceRoot(value)) + changeLength;
  return { changes, changeLength, limit };
}

const RELATIVE_RESOURCE_HINT = /(?:\[(?:figure|table|equation|embedded|object|chart|drawing)\b|(?:^|[\s([,;])(?:tables|figures|equations|stories|meta|slides|pages|sheets|sections|layout|binary|recalculated|hidden|all|embedded|objects|drawings|media)\/|\b(?:index|issues)\.txt\b|\b(?:diagnostics|provenance|source-map|data)\.json\b)/iu;

function lineNeedsResourceRoot(text: string): boolean {
  return RELATIVE_RESOURCE_HINT.test(text);
}

export function shouldOmitHeader(
  value: Pick<DocioTextValue, 'source' | 'route' | 'part' | 'facts' | 'documentDisclosure' | 'explore' | 'related' | 'omitted' | 'notes' | 'lines' | 'context'>,
  includeDiagnostics = false,
): boolean {
  if (value.documentDisclosure !== 'compact') return false;
  if (!isRootReading(value) || value.part || value.facts.recalculated || value.facts.converted || value.source.mount.includes('/embedded/')) return false;
  if (value.explore?.length || value.related.length || value.omitted.related) return false;
  if (value.omitted.notes || (includeDiagnostics && value.omitted.diagnostics && value.omitted.diagnosticsRoute)) return false;
  if (value.notes.some(note => note.code === 'WORD_EXTERNAL_STORIES' || note.code === 'WORD_IMAGE_ONLY_TEXT'
    || note.code === 'DRAWING_CONTENT_UNSUPPORTED' || note.code === 'DOC_BINARY_OTHER_STORIES'
    || note.code === 'DOC_INLINE_OBJECT_UNMAPPED' || note.code === 'EBOOK_IMAGE_UNAVAILABLE')) {
    return false;
  }
  for (const line of value.lines) {
    if (lineNeedsResourceRoot(line.text)) return false;
  }
  for (const line of value.context?.lines ?? []) {
    if (lineNeedsResourceRoot(line.text)) return false;
  }
  return true;
}

export function textEnvelope(value: DocioTextValue): Envelope {
  const { changes, limit } = readingPreamble(value);
  const showDocument = isDocumentReading(value) && value.documentDisclosure !== 'compact';
  const explore = renderExplore(value.explore);
  const hidden = showDocument || value.part?.kind === 'page' && value.offset === 1 ? hiddenNotice(value) : undefined;
  const notes = renderNotes(value.notes, value.omitted, showDocument);
  const related = renderRelated(value.root, value.related, value.omitted.related);
  const merges = renderMerges(value.context?.merges);
  const header = shouldOmitHeader(value, showDocument) ? undefined : renderHeader(value, value.notes);
  return {
    preamble: [
      ...changes,
      ...(header ? [header] : []),
      ...(explore ? [explore] : []),
      ...(hidden ? [hidden] : []),
      ...notes,
      ...(related ? [related] : []),
    ],
    preambleLimit: limit,
    context: [...(value.context?.lines.map(line => numberedLine(line, false)) ?? []), ...(merges ? [merges] : [])],
    footer: renderFooter(value),
    footerResourceUri: value.window.next?.file_path,
  };
}

function envelopeLines(envelope: Envelope, hasBody: boolean) {
  const before = [...envelope.preamble, ...envelope.context];
  const after = envelope.footer ? [...(hasBody ? [''] : []), envelope.footer] : [];
  return { before, after };
}

// Context rows and the delivered window are separate row groups whenever the
// skipped lines between them show as gaps, like grep's `--` between contexts.
function contextSeparator(envelope: Envelope, offset: number): string[] {
  const rows = envelope.context.filter(line => lineNumber(line) !== undefined);
  const last = rows.length ? lineNumber(rows.at(-1)!) : undefined;
  return last !== undefined && offset > last + 1 ? [GROUP_SEPARATOR] : [];
}

export function envelopeBytes(envelope: Envelope, hasBody: boolean): number {
  const { before, after } = envelopeLines(envelope, hasBody);
  const separator = hasBody && envelope.context.some(line => lineNumber(line) !== undefined) ? [GROUP_SEPARATOR] : [];
  return Buffer.byteLength([...before, ...separator, ...after].join('\n'));
}

function invalid(): never {
  throw new DocumentError('DOCUMENT_INTERNAL', 'Document reading produced an invalid text envelope.');
}

function pluginLine(line: string): boolean {
  return line.startsWith('(') && line.endsWith(')') && escapeLine(line) === line;
}

function lineNumber(line: string): number | undefined {
  const match = /^([1-9]\d*)[:\-] /u.exec(line);
  if (match && escapeLine(line, { keepTab: true }) === line) {
    return Number(match[1]);
  }
  return undefined;
}

// The delivered body has no wrapper lines: every row is a plugin line, a
// numbered source row (`N: ` selected, `N- ` context), the `--` row-group
// separator, or the blank separator before the footer.
export function isEnvelopeLine(line: string): boolean {
  return line === '' || line === GROUP_SEPARATOR || CONTENT_LINE.test(line) || lineNumber(line) !== undefined;
}

export function isEnvelopeContent(text: string): boolean {
  return text.length > 0 && text.split('\n').every(isEnvelopeLine);
}

function assertNumbered(lines: readonly string[], first: number, last: number): void {
  let prior = first - 1;
  for (const line of lines) {
    const number = lineNumber(line);
    if (number === undefined || number <= prior || number > last) {
      invalid();
    }
    prior = number;
  }
}

export function assertEnvelope(envelope: Envelope, offset: number): void {
  if ((envelope.preamble.length > 0 && (!envelope.preamble.every(pluginLine)
    || codePointLength(envelope.preamble.join('\n')) > envelope.preambleLimit))
    || (envelope.footer !== '' && !pluginLine(envelope.footer)) || codePointLength(envelope.footer) > footerLimit(envelope.footerResourceUri, envelope.footerFind)) {
    invalid();
  }
  const context = envelope.context.at(-1)?.startsWith('(Merged from above:') ? envelope.context.slice(0, -1)
    : envelope.context;
  if (context !== envelope.context && !pluginLine(envelope.context.at(-1)!)) {
    invalid();
  }
  assertNumbered(context, 1, offset - 1);
}

export function renderEnvelope(
  envelope: Envelope, lines: readonly ReadingLine[], offset: number, total: number,
): string {
  assertEnvelope(envelope, offset);
  const { before, after } = envelopeLines(envelope, lines.length > 0);
  const numbered = lines.map(line => numberedLine(line));
  assertNumbered(numbered, offset, total);
  return [...before, ...contextSeparator(envelope, offset), ...numbered, ...after].join('\n');
}

export function renderGroupedEnvelope(
  envelope: Envelope,
  entries: readonly ({ kind: 'heading'; text: string } | { kind: 'line'; line: ReadingLine })[],
  offset: number,
  total: number,
): string {
  assertEnvelope(envelope, offset);
  const hasBody = entries.length > 0;
  const { before, after } = envelopeLines(envelope, hasBody);
  const rendered: string[] = [];
  const numbered: string[] = [];
  for (const entry of entries) {
    if (entry.kind === 'heading') {
      if (!pluginLine(entry.text)) invalid();
      rendered.push(entry.text);
    } else {
      const line = numberedLine(entry.line);
      numbered.push(line);
      rendered.push(line);
    }
  }
  assertNumbered(numbered, offset, total);
  return [...before, ...contextSeparator(envelope, offset), ...rendered, ...after].join('\n');
}

export function renderText(value: DocioTextValue): string {
  if (value.repetitions?.length) {
    if (!validRepetitions(value)) invalid();
    const entries = [];
    let cursor = 0;
    for (const repeat of value.repetitions) {
      while (cursor < repeat.startLine - value.offset) entries.push({ kind: 'line' as const, line: value.lines[cursor++]! });
      entries.push({ kind: 'heading' as const, text: repetitionHeading(value, repeat) });
      cursor = repeat.endLine + 1 - value.offset;
    }
    while (cursor < value.lines.length) entries.push({ kind: 'line' as const, line: value.lines[cursor++]! });
    return renderGroupedEnvelope(textEnvelope(value), entries, value.offset, value.totalLines);
  }
  return renderEnvelope(textEnvelope(value), value.lines, value.offset, value.totalLines);
}
