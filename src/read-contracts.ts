import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import type textContracts from './contracts/read.schema.json';
import type argumentsSchema from './contracts/read-arguments.schema.json';

const string = { type: 'string' };
const integer = { type: 'integer' };
const list = (items: unknown) => ({ type: 'array', items });
const object = <T extends Record<string, unknown>>(properties: T, required = Object.keys(properties)) =>
  ({ type: 'object', properties, additionalProperties: false, required });

// DSH inlines every oneOf arm in its SDK. Declare the common interface once;
// validate each variant against the narrower shape derived from the same fields.
export function readContracts(base: typeof textContracts, args: typeof argumentsSchema) {
  const text = base.oneOf.find(b => b.properties.kind.const === 'docio-text')!;
  const image = base.oneOf.find(b => b.properties.kind.const === 'docio-image')!;
  const { offset, repetitions, units, context, related, ...common } = text.properties;
  const { totalLines, source, sourceChanged, versionHistoryHelp, part, facts, explore, omitted } = common;
  const unit = object({ kind: part!.properties.kind, index: integer, label: string }, ['kind', 'index']);
  const marker = text.properties.lines!.items.properties.marker;
  const pair = { cell: string, field: string };
  const cells = { ...pair, matches: { ...list(object(pair)), description: 'All cell-field pairs for multiple hits. The first also appears in cell and field' } };
  const line = {
    number: integer, text: string, role: { ...string, enum: ['body', 'hit', 'context', 'outline'] }, marker, unit,
    group: { ...integer, description: 'Zero-based index in groups; line numbers are local to that resource' },
    forHit: integer, matchStart: integer, matchEnd: integer,
    ...cells,
  };
  const navigation = (search: boolean) => {
    const filter = search ? { find: string } : { view: { ...string, const: 'outline' } };
    const properties = { ...common, kind: { ...string, const: search ? 'docio-search' : 'docio-outline' },
      mode: { ...string, const: search ? 'literal' : 'outline' }, ...(search && { find: string }),
      scanned: object({ from: integer, to: integer }),
      lines: list(object({ number: integer, text: string, role: { ...string, const: search ? 'hit' : 'outline' }, marker, unit, ...(search && cells) },
        ['number', 'text', 'role'])),
      window: object({ stop: common.window!.properties.stop, next: { oneOf: [
        object({ file_path: string, lines: string, limit: integer, ...filter }, ['file_path', 'lines', ...Object.keys(filter)]),
        { type: 'null' },
      ] } }),
    };
    return object(properties, [...text.required.filter(k => k in common), 'scanned', ...(search ? ['find'] : [])]);
  };
  const search = navigation(true), outline = navigation(false);
  const group = object({ file_path: string, totalLines, part, context, showExtent: { type: 'boolean', const: true }, outside: { type: 'boolean', const: true }, hints: list(string),
    facts, explore, related, omitted }, ['file_path', 'totalLines', 'hints']);
  const note = common.notes.items;
  const noteFields = { ...note.properties, group: integer };
  const view = {
    kind: { ...string, const: 'docio-view' }, path: string, source, sourceChanged, versionHistoryHelp, totalLines,
    mode: { ...string, enum: ['text', 'outline', 'literal', 'regex'] }, find: args.properties.find,
    hints: list(string), groups: list(group),
    notes: list(object(noteFields, [...note.required, 'group'])),
    lines: list(object(line, ['number', 'text', 'role', 'group'])),
    window: object({ stop: common.window!.properties.stop, next: { oneOf: [args, { type: 'null' }] } }),
  };
  const required = ['kind', 'path', 'mode', 'lines', 'totalLines', 'notes', 'window'];
  const variants = [text, search, outline, object(view, [...required, 'groups'])] as unknown as JsonSchemaNode[];
  const sdk = object({
    ...text.properties, ...view,
    kind: { ...string, enum: variants.map(v => v.properties!.kind!.const) },
    scanned: search.properties.scanned,
    lines: list(object(line, ['number', 'text', 'role'])),
    notes: list(object(noteFields, note.required)),
  }, required);
  return { variants, sdk: sdk as unknown as JsonSchemaNode, image: image as unknown as JsonSchemaNode };
}
