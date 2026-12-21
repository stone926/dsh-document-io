import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import type textContracts from './contracts/read.schema.json';
import type argumentsSchema from './contracts/read-arguments.schema.json';

const string = { type: 'string' };
const integer = { type: 'integer' };
const boolean = { type: 'boolean' };
const list = (items: unknown) => ({ type: 'array', items });
const object = <T extends Record<string, unknown>>(properties: T, required = Object.keys(properties)) =>
  ({ type: 'object', properties, additionalProperties: false, required });

const searchField = { ...string, enum: ['value', 'formula', 'comment', 'link'] };

// Find is both a legacy input shape and the per-group search description:
// literal searches carry ignoreCase/raw, regex searches carry normalize/ignoreCase.
const findSchema = {
  oneOf: [
    string,
    object({ text: string, field: searchField, ignoreCase: boolean, raw: boolean, before: integer, after: integer }, ['text']),
    object({ regex: string, field: searchField, normalize: boolean, ignoreCase: boolean, raw: boolean, before: integer, after: integer }, ['regex']),
  ],
};

// Reads issued by a query return only the opaque resume object. Legacy query
// arguments remain accepted by the result schema for internal single-source
// intermediate values asserted during development.
const nextSchema = {
  oneOf: [
    object({ resume: string }, ['resume']),
    { type: 'object', properties: { file_path: string }, required: ['file_path'] },
    { type: 'null' },
  ],
};

const windowSchema = object({ stop: { ...string, enum: ['end', 'window', 'limit', 'cap'] }, next: nextSchema }, ['stop', 'next']);

// DSH inlines every oneOf arm in its SDK. Declare the common interface once;
// validate each variant against the narrower shape derived from the same fields.
export function readContracts(base: typeof textContracts, _args: typeof argumentsSchema) {
  const text = base.oneOf.find(b => b.properties.kind.const === 'docio-text')!;
  const image = base.oneOf.find(b => b.properties.kind.const === 'docio-image')!;
  const { offset, repetitions, units, context, related, ...common } = text.properties;
  const { totalLines, source, sourceChanged, versionHistoryHelp, part, facts, explore, omitted } = common;
  const unit = object({ kind: part!.properties.kind, index: integer, label: string }, ['kind', 'index']);
  const pair = { cell: string, field: string };
  const cells = { ...pair, matches: { ...list(object(pair)), description: 'All cell-field pairs for multiple hits. The first also appears in cell and field' } };
  const line = {
    number: integer, text: string, role: { ...string, enum: ['body', 'hit', 'context', 'outline'] }, unit,
    group: { ...integer, description: 'Zero-based index in groups; line numbers are local to that resource' },
    forHit: integer, matchStart: integer, matchEnd: integer,
    ...cells,
  };
  const group = object({
    file_path: string, totalLines, part, showExtent: { type: 'boolean', const: true },
    outside: { type: 'boolean', const: true }, hints: list(string),
    facts, explore, related, omitted,
    mode: { ...string, enum: ['text', 'outline', 'literal', 'regex'] },
    find: findSchema,
    outline: { type: 'boolean', const: true },
    source,
    query: string,
    error: object({ code: string, message: string }),
  }, ['file_path', 'totalLines', 'hints']);
  const note = common.notes.items;
  const noteFields = { ...note.properties, group: integer };
  const view = {
    kind: { ...string, const: 'docio-view' }, path: string, query: string,
    documentDisclosure: { ...string, const: 'compact' },
    source, sourceChanged, versionHistoryHelp, totalLines,
    mode: { ...string, enum: ['text', 'outline', 'literal', 'regex'] }, find: findSchema,
    hints: list(string), groups: list(group),
    notes: list(object(noteFields, [...note.required, 'group'])),
    lines: list(object(line, ['number', 'text', 'role', 'group'])),
    window: windowSchema,
  };
  const required = ['kind', 'path', 'mode', 'lines', 'totalLines', 'notes', 'window'];
  const variants = [text, object(view, [...required, 'groups'])] as unknown as JsonSchemaNode[];
  const sdk = object({
    ...text.properties, ...view,
    kind: { ...string, enum: variants.map(v => v.properties!.kind!.const) },
    lines: list(object(line, ['number', 'text', 'role'])),
    notes: list(object(noteFields, note.required)),
  }, required);
  return { variants, sdk: sdk as unknown as JsonSchemaNode, image: image as unknown as JsonSchemaNode };
}
