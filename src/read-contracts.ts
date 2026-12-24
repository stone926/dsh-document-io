import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import type textContracts from './contracts/read.schema.json';
import type argumentsSchema from './contracts/read-arguments.schema.json';

const string = { type: 'string' };
const integer = { type: 'integer' };
const openRecord = { type: 'object', additionalProperties: true };
const list = (items: unknown) => ({ type: 'array', items });
const object = <T extends Record<string, unknown>>(properties: T, required = Object.keys(properties)) =>
  ({ type: 'object', properties, additionalProperties: false, required });
const openObject = <T extends Record<string, unknown>>(properties: T, required: string[] = []) =>
  ({ type: 'object', properties, additionalProperties: true, ...(required.length ? { required } : {}) });

export function sdkSourceSchema() {
  return openObject({
    displayPath: string,
    format: string,
    mount: string,
  }, ['displayPath', 'format', 'mount']);
}

export function sdkNoteSchema(
  note: { properties: Record<string, unknown>; required: string[] },
  withGroup = false,
) {
  return openObject({
    code: string,
    severity: string,
    scope: string,
    message: string,
    impact: string,
    unit: openObject({ kind: string, index: integer }, ['kind', 'index']),
    units: openObject({ kind: string, indices: list(integer) }, ['kind', 'indices']),
    count: integer,
    ...(withGroup ? { group: integer } : {}),
    params: openRecord,
  }, note.required);
}

export function mergeImageSdkSchema(originalSchema: JsonSchemaNode, docioImageSdk: JsonSchemaNode): JsonSchemaNode {
  const rec = originalSchema as unknown as { type?: unknown; properties?: Record<string, unknown> };
  if (rec?.type !== 'object' || !rec.properties) {
    return { oneOf: [originalSchema, docioImageSdk] } as unknown as JsonSchemaNode;
  }
  const docioProps = (docioImageSdk as unknown as { properties: Record<string, unknown> }).properties;
  return openObject({ ...rec.properties, ...docioProps }) as unknown as JsonSchemaNode;
}

// DSH inlines every oneOf arm in its SDK without $ref. Keep full per-variant
// strict schemas for internal invariant validation, and project a concise,
// unified SDK interface for programmatic callers.
export function readContracts(base: typeof textContracts, args: typeof argumentsSchema) {
  const text = base.oneOf.find(b => b.properties.kind.const === 'docio-text')!;
  const image = base.oneOf.find(b => b.properties.kind.const === 'docio-image')!;
  const { offset, repetitions: _repetitions, units, context, related, ...common } = text.properties;
  const { totalLines, source, sourceChanged, versionHistoryHelp, part, facts, explore, omitted } = common;
  const unit = object({ kind: part!.properties.kind, index: integer, label: string }, ['kind', 'index']);
  const marker = text.properties.lines!.items.properties.marker;
  const structuredCells = text.properties.lines!.items.properties.cells;
  const pair = { cell: string, field: string };
  const matchCells = {
    ...pair,
    matches: { ...list(object(pair)), description: 'All cell-field pairs for multiple hits' },
  };
  const line = {
    number: integer,
    text: string,
    role: { ...string, enum: ['body', 'hit', 'context', 'outline'] },
    marker,
    unit,
    cells: structuredCells,
    group: { ...integer, description: '0-based groups index' },
    forHit: integer,
    matchStart: integer,
    matchEnd: integer,
    ...matchCells,
  };
  const navigation = (search: boolean) => {
    const filter = search
      ? { find: string, cells: { type: 'boolean', const: true } }
      : { view: { ...string, const: 'outline' } };
    const nextRequired = search ? ['file_path', 'lines', 'find'] : ['file_path', 'lines', 'view'];
    const properties = {
      ...common,
      kind: { ...string, const: search ? 'docio-search' : 'docio-outline' },
      mode: { ...string, const: search ? 'literal' : 'outline' },
      ...(search && { find: string }),
      scanned: object({ from: integer, to: integer }),
      lines: list(object({
        number: integer,
        text: string,
        role: { ...string, const: search ? 'hit' : 'outline' },
        marker,
        unit,
        ...(search && { cells: structuredCells, ...matchCells }),
      }, ['number', 'text', 'role'])),
      window: object({
        stop: common.window!.properties.stop,
        next: {
          oneOf: [
            object({ file_path: string, lines: string, limit: integer, ...filter }, nextRequired),
            { type: 'null' },
          ],
        },
      }),
    };
    return object(properties, [...text.required.filter(k => k in common), 'scanned', ...(search ? ['find'] : [])]);
  };
  const search = navigation(true), outline = navigation(false);
  const group = object({
    file_path: string, totalLines, part, context,
    showExtent: { type: 'boolean', const: true },
    outside: { type: 'boolean', const: true },
    hints: list(string),
    facts, explore, related, omitted,
  }, ['file_path', 'totalLines', 'hints']);
  const note = common.notes.items;
  const noteFields = { ...note.properties, group: integer };
  const view = {
    kind: { ...string, const: 'docio-view' },
    path: string,
    root: string,
    source,
    sourceChanged,
    versionHistoryHelp,
    documentDisclosure: common.documentDisclosure,
    totalLines,
    mode: { ...string, enum: ['text', 'outline', 'literal', 'regex'] },
    find: args.properties.find,
    hints: list(string),
    groups: list(group),
    notes: list(object(noteFields, [...note.required, 'group'])),
    lines: list(object(line, ['number', 'text', 'role', 'group'])),
    window: object({ stop: common.window!.properties.stop, next: { oneOf: [args, { type: 'null' }] } }),
  };
  const required = ['kind', 'path', 'mode', 'lines', 'totalLines', 'notes', 'window'];
  const variants = [text, search, outline, object(view, [...required, 'groups'])] as unknown as JsonSchemaNode[];

  const sdkSource = sdkSourceSchema();
  const sdkPart = openObject({
    kind: string,
    index: integer,
    total: integer,
    label: string,
    range: string,
    visibility: string,
  }, ['kind', 'index']);
  const sdkUnit = openObject({ kind: string, index: integer, label: string }, ['kind', 'index']);
  const sdkUnits = openObject({
    kind: string,
    total: integer,
    exact: { type: 'boolean' },
    spans: list(openObject({
      unit: integer,
      startLine: integer,
      endLine: integer,
      label: string,
    }, ['unit', 'startLine', 'endLine'])),
  }, ['kind', 'total', 'exact', 'spans']);
  const sdkGroup = openObject({
    file_path: string,
    totalLines,
    part: sdkPart,
    hints: list(string),
  }, ['file_path', 'totalLines', 'hints']);
  const sdkNext = {
    ...openObject({
      file_path: string,
      lines: string,
      limit: integer,
      resume: string,
    }, ['file_path']),
    description: 'Next read() arguments',
  };
  const sdkMatch = openObject(pair, ['cell', 'field']);
  const sdkLine = openObject({
    number: integer,
    text: string,
    role: line.role,
    marker,
    unit: sdkUnit,
    cells: structuredCells,
    group: line.group,
    forHit: integer,
    matchStart: integer,
    matchEnd: integer,
    cell: string,
    field: string,
    matches: list(sdkMatch),
  }, ['number', 'text', 'role']);
  const sdk = openObject({
    kind: { ...string, enum: variants.map(v => v.properties!.kind!.const) },
    path: string,
    root: { ...string, description: 'Document base URI' },
    resourceUri: string,
    route: string,
    source: sdkSource,
    sourceChanged,
    mode: view.mode,
    find: { oneOf: [{ type: 'string' }, openRecord] },
    part: sdkPart,
    offset,
    totalLines,
    scanned: search.properties.scanned,
    units: sdkUnits,
    hints: list(string),
    explore,
    related,
    groups: list(sdkGroup),
    notes: list(sdkNoteSchema(note, true)),
    lines: list(sdkLine),
    window: object({
      stop: common.window!.properties.stop,
      next: { oneOf: [sdkNext, { type: 'null' }] },
    }),
  }, required);

  const imageSdk = openObject({
    kind: image.properties.kind,
    root: { ...string, description: 'Document base URI' },
    source: sdkSource,
    sourceChanged,
    dpi: image.properties.dpi,
    unitTotal: image.properties.unitTotal,
    images: list(openObject({
      resourceUri: string,
      image: openObject({
        attachmentRef: string,
        mimeType: string,
        width: integer,
        height: integer,
        bytes: integer,
        name: string,
      }, ['attachmentRef', 'mimeType', 'width', 'height', 'bytes']),
      label: openObject({
        format: string,
        unitKind: string,
        index: integer,
        total: integer,
        sheet: string,
        range: string,
        evidence: string,
      }, ['format', 'evidence']),
    }, ['resourceUri', 'image', 'label'])),
    panels: image.properties.panels,
    notes: list(sdkNoteSchema(image.properties.notes.items, false)),
  }, ['kind', 'root', 'source', 'images', 'notes']);

  return {
    variants,
    sdk: sdk as unknown as JsonSchemaNode,
    image: image as unknown as JsonSchemaNode,
    imageSdk: imageSdk as unknown as JsonSchemaNode,
  };
}
