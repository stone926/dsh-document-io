import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import { parseResourceUri, resourceUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import { escapeLine } from '../line-escape.js';
import type { ViewResult } from './result.js';
import { describeFind } from './find.js';

const string = { type: 'string' };
const integer = { type: 'integer' };
const list = (items: unknown) => ({ type: 'array', items });
const object = (properties: Record<string, unknown>, required = Object.keys(properties)) =>
  ({ type: 'object', properties, additionalProperties: false, required });

export function viewSchema({ source, part }: { source: unknown; part?: unknown },
  argumentsSchema: { properties: { find: unknown } }): JsonSchemaNode {
  const unit = object({ kind: { ...string, enum: ['page', 'slide', 'sheet', 'section'] }, index: integer, label: string },
    ['kind', 'index']);
  const line = object({
    number: integer, text: string, role: { ...string, enum: ['body', 'hit', 'context', 'outline'] }, unit,
    forHit: integer, matchStart: integer, matchEnd: integer, cell: string, field: string,
  }, ['number', 'text', 'role']);
  const group = object({ file_path: string, totalLines: integer, part, outside: { type: 'boolean', const: true }, notes: list(string), lines: list(line) },
    ['file_path', 'totalLines', 'notes', 'lines']);
  return object({
    kind: { ...string, const: 'docio-view' }, schemaVersion: { ...integer, const: 6 },
    path: string, source, sourceChanged: { type: 'boolean', const: true }, versionHistoryHelp: { type: 'boolean', const: true },
    mode: { ...string, enum: ['text', 'outline', 'literal', 'regex'] }, find: argumentsSchema.properties.find,
    notes: list(string), groups: list(group),
    window: object({ stop: { ...string, enum: ['end', 'limit', 'window', 'cap'] },
      next: { oneOf: [argumentsSchema, { type: 'null' }] } }),
  }, ['kind', 'schemaVersion', 'path', 'mode', 'groups', 'window']) as JsonSchemaNode;
}

function requireValue(condition: unknown): asserts condition {
  if (!condition) throw new TypeError('Invalid text view result.');
}

export function assertView(value: ViewResult): ViewResult {
  const { groups, mode, window, source, path } = value;
  const search = mode === 'literal' || mode === 'regex';
  const filter = value.find !== undefined ? describeFind(value.find) : undefined;
  requireValue(groups.length && path && (search ? filter?.mode === mode && filter.pattern : !filter));
  requireValue(!value.versionHistoryHelp || value.sourceChanged);
  requireValue((window.stop === 'end') === (window.next === null));
  if (source) {
    requireValue(source.displayPath === path && source.version && Number.isSafeInteger(source.version) && source.version > 0);
    requireValue(!source.versionRoot || source.versionRoot === resourceUri(source.mount, '', source.version));
  } else requireValue(groups.length === 1 && !value.sourceChanged);
  const checkPath = (uri: string) => {
    if (!source) return requireValue(path === uri);
    const parsed = parseResourceUri(uri);
    requireValue((parsed.version === source.version || parsed.route === VERSION_HISTORY_ROUTE) && parsed.mount === source.mount);
  };
  if (window.next) {
    checkPath(window.next.file_path);
    const { find, resume } = window.next;
    const next = find !== undefined ? describeFind(find) : undefined;
    requireValue(resume && next?.mode === filter?.mode && next?.pattern === filter?.pattern
      && next?.field === filter?.field && next?.normalize === filter?.normalize);
  }
  const safeNote = (note: string) => note.startsWith('(') && note.endsWith(')') && escapeLine(note) === note;
  if (value.notes) requireValue(source && value.notes.every(safeNote));
  const seen = new Set<string>();
  for (const group of groups) {
    checkPath(group.file_path);
    requireValue(!seen.has(group.file_path) && Number.isSafeInteger(group.totalLines) && group.totalLines >= 0);
    seen.add(group.file_path);
    requireValue(!group.outside || !group.lines.length);
    requireValue(group.notes.every(safeNote));
    if (group.part) {
      const { index, total } = group.part;
      requireValue(source && Number.isSafeInteger(index) && index > 0
        && (total === undefined || Number.isSafeInteger(total) && total >= index));
    }
    let last = 0;
    for (const line of group.lines) {
      requireValue(Number.isSafeInteger(line.number) && line.number > last && line.number <= group.totalLines);
      requireValue(escapeLine(line.text, { keepTab: true, embedded: true }) === line.text);
      requireValue(search ? line.role === 'hit' || line.role === 'context' : line.role === (mode === 'text' ? 'body' : 'outline'));
      if (line.unit) requireValue(Number.isSafeInteger(line.unit.index) && line.unit.index > 0);
      if (line.forHit !== undefined) requireValue(line.role === 'context' && Number.isSafeInteger(line.forHit)
        && line.forHit > 0 && line.forHit <= group.totalLines);
      if (line.matchStart !== undefined || line.matchEnd !== undefined) {
        requireValue(line.role === 'hit' && line.matchStart && line.matchEnd && line.matchStart > 0
          && line.matchStart <= line.number && line.matchEnd >= line.number && line.matchEnd <= group.totalLines);
      }
      if (line.cell || line.field) requireValue(line.role === 'hit' && /^[A-Z]{1,3}[1-9]\d*$/u.test(line.cell ?? '')
        && ['value', 'formula', 'comment', 'link'].includes(line.field ?? ''));
      last = line.number;
    }
  }
  return value;
}
