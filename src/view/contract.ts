import { validCellLocation } from './cell-matches.js';
import { validLineMarker } from '../line-marker.js';
import { parseResourceUri, resourceUri, sourceRootUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import { escapeLine } from '../line-escape.js';
import { isDocumentReading } from '../presentation/header.js';
import { groupLines, type ViewResult } from './result.js';
import { describeFind } from './find.js';

function requireValue(condition: unknown): asserts condition {
  if (!condition) throw new TypeError('Invalid text view result.');
}

export function assertView(value: ViewResult): ViewResult {
  const { mode, window, source, path } = value;
  let previous = 0;
  for (const line of value.lines) {
    requireValue(Number.isSafeInteger(line.group) && line.group >= previous && line.group < value.groups.length);
    previous = line.group;
  }
  const groups = groupLines(value);
  requireValue(value.notes.every(note => Number.isSafeInteger(note.group) && !!groups[note.group]));
  requireValue(Number.isSafeInteger(value.totalLines) && value.totalLines === groups.reduce((n, group) => n + group.totalLines, 0));
  const search = mode === 'literal' || mode === 'regex';
  const filter = value.find !== undefined ? describeFind(value.find) : undefined;
  requireValue(groups.length && path && (search ? filter?.mode === mode && filter.pattern : !filter));
  if (source) {
    requireValue(source.version && Number.isSafeInteger(source.version) && source.version > 0);
    requireValue(!source.versionRoot || source.versionRoot === resourceUri(source.mount, '', source.version));
    const isHistory = groups.length === 1 && parseResourceUri(groups[0]!.file_path).route === VERSION_HISTORY_ROUTE;
    requireValue(value.root === sourceRootUri(source, isHistory));
  } else {
    const group = groups[0]!;
    requireValue(value.root === undefined && groups.length === 1 && !value.sourceChanged && !value.notes.length && !group.part && !group.context
      && !group.facts && !group.omitted && !group.related && !group.explore && !group.hints.length);
  }
  const checkPath = (uri: string, allowRelativePlain = false) => {
    if (!source) return requireValue(allowRelativePlain ? (uri.length > 0 && !uri.startsWith('docio://')) : path === uri);
    const parsed = parseResourceUri(uri);
    requireValue((parsed.version === source.version || parsed.route === VERSION_HISTORY_ROUTE) && parsed.mount === source.mount);
  };
  if (window.next) {
    checkPath(window.next.file_path, true);
    const { find, resume, lines } = window.next;
    const next = find !== undefined ? describeFind(find) : undefined;
    const plainLinesContinuation = !source && mode === 'text' && typeof lines === 'string' && /^[1-9]\d*-(?:[1-9]\d*)?$/u.test(lines);
    requireValue((resume || plainLinesContinuation) && (window.next.view === 'outline') === (mode === 'outline')
      && next?.mode === filter?.mode && next?.pattern === filter?.pattern
      && next?.field === filter?.field && next?.normalize === filter?.normalize);
  }
  const safeNote = (note: string) => note.startsWith('(') && note.endsWith(')') && escapeLine(note) === note;
  if (value.hints) requireValue(source && value.hints.every(safeNote));
  const seen = new Set<string>();
  for (const group of groups) {
    checkPath(group.file_path);
    requireValue(!seen.has(group.file_path) && Number.isSafeInteger(group.totalLines) && group.totalLines >= 0);
    seen.add(group.file_path);
    requireValue(!group.outside || !group.lines.length);
    if (group.showExtent) {
      requireValue(source && mode === 'text' && !group.part && group.facts?.unitTotal
        && isDocumentReading({ source, route: parseResourceUri(group.file_path).route }));
    }
    requireValue(group.hints.every(safeNote));
    if (group.context) {
      requireValue(source && group.lines.length > 0 && (group.context.lines.length > 0 || (group.context.merges?.length ?? 0) > 0));
      let previousContext = 0;
      const firstBody = group.lines[0]!.number;
      for (const row of group.context.lines) {
        requireValue(Number.isSafeInteger(row.number) && row.number > previousContext && row.number < firstBody);
        requireValue(escapeLine(row.text, { keepTab: true, embedded: true }) === row.text);
        requireValue(validLineMarker(row.marker, row.text, group.part, 'context'));
        previousContext = row.number;
      }
    }
    let last = 0;
    for (const line of group.lines) {
      requireValue(Number.isSafeInteger(line.number) && line.number > last && line.number <= group.totalLines);
      requireValue(escapeLine(line.text, { keepTab: true, embedded: true }) === line.text);
      requireValue(search ? line.role === 'hit' || line.role === 'context' : line.role === (mode === 'text' ? 'body' : 'outline'));
      if (!source) requireValue(line.marker === undefined);
      else requireValue(validLineMarker(line.marker, line.text, line.unit ?? group.part, line.role));
      if (line.unit) requireValue(Number.isSafeInteger(line.unit.index) && line.unit.index > 0);
      if (line.forHit !== undefined) requireValue(line.role === 'context' && Number.isSafeInteger(line.forHit)
        && line.forHit > 0 && line.forHit <= group.totalLines);
      if (line.matchStart !== undefined || line.matchEnd !== undefined) {
        requireValue(line.role === 'hit' && line.matchStart && line.matchEnd && line.matchStart > 0
          && line.matchStart <= line.number && line.matchEnd >= line.number && line.matchEnd <= group.totalLines);
      }
      requireValue(validCellLocation(line));
      if (line.cells !== undefined) {
        requireValue(Array.isArray(line.cells) && line.cells.length > 0
          && line.cells.every(c => c.ref.length > 0 && Number.isSafeInteger(c.row) && c.row > 0
            && Number.isSafeInteger(c.col) && c.col > 0));
      }
      last = line.number;
    }
  }
  return value;
}
