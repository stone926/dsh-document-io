import { validCellLocation } from './cell-matches.js';
import { parseResourceUri, resourceUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import { escapeLine } from '../line-escape.js';
import { groupLines, type ViewResult } from './result.js';
import { describeFind } from './find.js';
import type { Operation } from './find.js';

function requireValue(condition: unknown): asserts condition {
  if (!condition) throw new TypeError('Invalid text view result.');
}

const MODES = new Set<Operation['kind']>(['text', 'outline', 'literal', 'regex']);

function searchMode(mode: Operation['kind']): boolean {
  return mode === 'literal' || mode === 'regex';
}

export function assertView(value: ViewResult): ViewResult {
  const { window, source, path } = value;
  requireValue(MODES.has(value.mode) && typeof path === 'string' && path.length > 0);
  let previous = 0;
  for (const line of value.lines) {
    requireValue(Number.isSafeInteger(line.group) && line.group >= previous && line.group < value.groups.length);
    previous = line.group;
  }
  const groups = groupLines(value);
  requireValue(groups.length > 0);
  requireValue(value.notes.every(note => Number.isSafeInteger(note.group) && !!groups[note.group]));
  requireValue(Number.isSafeInteger(value.totalLines) && value.totalLines === groups.reduce((n, group) => n + group.totalLines, 0));
  if (source) {
    requireValue(source.version === undefined || Number.isSafeInteger(source.version) && source.version > 0);
    requireValue(!source.versionRoot || source.version === undefined || source.versionRoot === resourceUri(source.mount, '', source.version));
  }
  const checkSource = (candidate: NonNullable<ViewResult['source']>) => {
    requireValue(candidate.version === undefined || Number.isSafeInteger(candidate.version) && candidate.version > 0);
    requireValue(!candidate.versionRoot || candidate.version === undefined || candidate.versionRoot === resourceUri(candidate.mount, '', candidate.version));
  };
  const checkPath = (uri: string, against?: ViewResult['source']) => {
    if (against) {
      const parsed = parseResourceUri(uri);
      requireValue(parsed.mount === against.mount);
      if (parsed.version === against.version || parsed.route === VERSION_HISTORY_ROUTE) return;
      // Model reads without a pinned version may use the stable alias root
      // (`docio://mount`); the source still carries its effective version.
      requireValue(parsed.version === undefined && against.versionRoot === undefined && parsed.route === 'reading.txt');
    }
  };
  if (window.next) {
    if ('resume' in window.next && !('file_path' in window.next)) {
      requireValue(typeof window.next.resume === 'string' && window.next.resume.length > 0);
    } else {
      const legacy = window.next as { file_path: string; find?: import('./find.js').Find; resume?: string; view?: string };
      checkPath(legacy.file_path, source);
      const { find, resume } = legacy;
      const next = find !== undefined ? describeFind(find) : undefined;
      const topFilter = value.find !== undefined ? describeFind(value.find) : undefined;
      requireValue(resume && (legacy.view === 'outline') === (value.mode === 'outline')
        && next?.mode === topFilter?.mode && next?.pattern === topFilter?.pattern
        && next?.field === topFilter?.field && next?.normalize === topFilter?.normalize);
    }
  }
  const safeNote = (note: string) => note.startsWith('(') && note.endsWith(')') && escapeLine(note) === note;
  if (value.hints) requireValue(value.hints.every(safeNote));
  const seenSources = new Set<string>();
  for (const group of groups) {
    if (group.error !== undefined) {
      requireValue(!group.lines.length && group.totalLines === 0
        && typeof group.error.code === 'string' && group.error.code.length > 0
        && typeof group.error.message === 'string' && group.error.message.length > 0
        && group.hints.every(safeNote));
      continue;
    }
    if (group.source) {
      checkSource(group.source);
      checkPath(group.file_path, group.source);
    } else if (source) {
      checkPath(group.file_path, source);
    } else {
      requireValue(typeof group.file_path === 'string' && group.file_path.length > 0);
    }
    if (group.source) {
      const key = group.source.mount + '\u0000' + (group.source.version ?? '') + '\u0000' + group.source.displayPath;
      seenSources.add(key);
    }
    const mode = group.mode ?? value.mode;
    requireValue(MODES.has(mode));
    const find = group.find ?? (searchMode(mode) ? value.find : undefined);
    const filter = find !== undefined ? describeFind(find) : undefined;
    requireValue(searchMode(mode) ? filter?.mode === mode : filter === undefined);
    requireValue(Number.isSafeInteger(group.totalLines) && group.totalLines >= 0);
    requireValue(group.hints.every(safeNote));
    if (group.query !== undefined) requireValue(typeof group.query === 'string' && group.query.length > 0);
    requireValue(!group.outside || !group.lines.length);
    if (group.showExtent) {
      requireValue(mode === 'text' && !group.part && group.facts?.unitTotal && group.lines[0]?.number === 1
        && group.lines[0].unit?.kind === 'section' && parseResourceUri(group.file_path).route === 'reading.txt');
    }
    let last = 0;
    for (const line of group.lines) {
      requireValue(Number.isSafeInteger(line.number) && line.number > last && line.number <= group.totalLines);
      requireValue(escapeLine(line.text, { keepTab: true, embedded: true }) === line.text);
      requireValue(searchMode(mode) ? line.role === 'hit' || line.role === 'context'
        : line.role === (mode === 'text' ? 'body' : 'outline'));
      if (line.unit) requireValue(Number.isSafeInteger(line.unit.index) && line.unit.index > 0);
      if (line.forHit !== undefined) requireValue(line.role === 'context' && Number.isSafeInteger(line.forHit)
        && line.forHit > 0 && line.forHit <= group.totalLines);
      if (line.matchStart !== undefined || line.matchEnd !== undefined) {
        requireValue(line.role === 'hit' && line.matchStart && line.matchEnd && line.matchStart > 0
          && line.matchStart <= line.number && line.matchEnd >= line.number && line.matchEnd <= group.totalLines);
      }
      requireValue(validCellLocation(line));
      last = line.number;
    }
  }
  return value;
}
