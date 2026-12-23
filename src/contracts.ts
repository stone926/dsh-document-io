import { validCellLocation } from './view/cell-matches.js';
import { validLineMarker } from './line-marker.js';
import { assertView } from './view/contract.js';
import { exportContracts } from './export-contracts.js';
import { mergeImageSdkSchema, readContracts } from './read-contracts.js';
import { validRepetitions } from './presentation/repetitions.js';
import type { ViewResult } from './view/result.js';
import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import { validateJsonSchemaValue } from '@deepseek-ai/dsh-tools';
import type { DocioNavigationValue, DocioTextValue } from './read-window-types.js';
import type { ImageReadResult } from './resource-types.js';
import { createRequire } from 'node:module';
import { packagePath } from './package-root.js';
import { parseResourceUri, readingContinuationUri, resourceUri } from './resource-uri.js';

const require = createRequire(packagePath('dist', 'index.js'));
const readTemplates: typeof import('./contracts/read.schema.json') =
  require('./contracts/read.schema.json');
export const readArgumentsSchema: typeof import('./contracts/read-arguments.schema.json') =
  require('./contracts/read-arguments.schema.json');
const exportTemplate: typeof import('./contracts/export.schema.json') =
  require('./contracts/export.schema.json');
export const exportArgumentsSchema: typeof import('./contracts/export-arguments.schema.json') =
  require('./contracts/export-arguments.schema.json');
export const errorSchema: typeof import('./contracts/error.schema.json') =
  require('./contracts/error.schema.json');
const { variants, sdk, image, imageSdk } = readContracts(readTemplates, readArgumentsSchema);
const { variants: exportVariants, sdk: exportSdk } = exportContracts(exportTemplate, readTemplates);
export const exportSchema = { oneOf: exportVariants };
export const exportSdkSchema = exportSdk;
export const readBaseSchema = { oneOf: [...variants, image] };
export const readTextSchema = sdk;
export const imageReadSchema = image;
export const imageSdkSchema = imageSdk;
export { mergeImageSdkSchema };

type PublicRead = DocioTextValue | DocioNavigationValue | ImageReadResult | ViewResult;

function requireValue(condition: unknown, message: string): asserts condition {
  if (!condition) throw new TypeError(message);
}

function positive(value: number): boolean {
  return Number.isSafeInteger(value) && value >= 1;
}

function count(value: number): boolean {
  return Number.isSafeInteger(value) && value >= 0;
}

type Details = Pick<DocioTextValue, 'totalLines' | 'part' | 'explore'>
  & Partial<Pick<DocioTextValue, 'facts' | 'omitted' | 'related'>>;

function validateDetails(value: Details) {
  requireValue(value.facts && value.omitted, 'Missing document details.');
  requireValue(Number.isSafeInteger(value.totalLines) && value.totalLines >= 0, 'Invalid document line total.');
  requireValue([value.omitted.notes, value.omitted.related, value.omitted.diagnostics].every(count),
    'Invalid omitted entry count.');
  const { visualOnlyObjectCount, uniqueVisualObjectCount, drawingsNotExtracted, pagesWithoutText, unitTotal } = value.facts;
  requireValue([visualOnlyObjectCount, uniqueVisualObjectCount, drawingsNotExtracted, pagesWithoutText, unitTotal]
    .every(item => item === undefined || count(item))
    && (uniqueVisualObjectCount === undefined || (visualOnlyObjectCount !== undefined && uniqueVisualObjectCount < visualOnlyObjectCount)),
  'Invalid reading fact count.');
  if (value.part) {
    requireValue(positive(value.part.index) && (value.part.total === undefined || (positive(value.part.total) && value.part.index <= value.part.total)),
      'Invalid document selection.');
  }
  for (const reference of value.related ?? []) parseResourceUri(reference.uri);
  for (const item of value.explore ?? []) parseResourceUri(item.uri);
}

function assertSparseNavigation(value: DocioNavigationValue): void {
  const { from, to } = value.scanned;
  requireValue(positive(from) && from <= value.totalLines + 1 && Number.isSafeInteger(to)
    && to >= from - 1 && to <= value.totalLines, 'Invalid navigation scan bounds.');
  if (value.kind === 'docio-search') {
    const pattern = value.find;
    requireValue(pattern === pattern.trim() && pattern.length > 0 && [...pattern].length <= 200,
      'Invalid document search pattern.');
  }
  let previous = from - 1;
  for (const line of value.lines) {
    requireValue(positive(line.number) && line.number > previous && line.number <= to
      && (!line.unit || positive(line.unit.index)) && validCellLocation(line) && validStructuredCells(line.cells)
      && validLineMarker(line.marker, line.text, line.unit ?? value.part, line.role), 'Invalid sparse navigation lines.');
    previous = line.number;
  }
  if (to === value.totalLines) {
    requireValue(value.window.next === null, 'Invalid end of document navigation.');
  } else {
    const next = value.window.next;
    requireValue(next && next.file_path === readingContinuationUri(value) && next.lines === (to + 1) + '-'
      && (value.kind === 'docio-search' ? next.find === value.find : next.view === 'outline')
      && value.lines.length > 0 && previous === to,
      'Invalid document navigation continuation.');
  }
}

const READ_BRANCHES = new Map<unknown, JsonSchemaNode>(
  (readBaseSchema.oneOf as unknown as (JsonSchemaNode & { properties: { kind: { const: string } } })[])
    .map(branch => [branch.properties.kind.const, branch]));

function assertReadShape(input: unknown): PublicRead {
  const branch = input !== null && typeof input === 'object' ? READ_BRANCHES.get((input as { kind?: unknown }).kind) : undefined;
  requireValue(branch && !validateJsonSchemaValue(branch, input).length,
    'Document service returned an invalid read value.');
  return input as PublicRead;
}

const VALIDATED_FROZEN_READS = new WeakSet<object>();

function validStructuredCells(cells: unknown): boolean {
  if (cells === undefined) return true;
  if (!Array.isArray(cells) || cells.length === 0) return false;
  return cells.every(cell => cell !== null && typeof cell === 'object'
    && typeof (cell as { ref?: unknown }).ref === 'string' && (cell as { ref: string }).ref.length > 0
    && positive((cell as { row: number }).row) && positive((cell as { col: number }).col));
}

export function assertDocioRead(input: unknown): PublicRead {
  if (input !== null && typeof input === 'object' && VALIDATED_FROZEN_READS.has(input)) {
    return input as PublicRead;
  }
  const checked = assertDocioInvariants(assertReadShape(input));
  if (Object.isFrozen(checked)) VALIDATED_FROZEN_READS.add(checked);
  return checked;
}

export function assertDocioInvariants<T extends PublicRead>(value: T): T {
  if (VALIDATED_FROZEN_READS.has(value)) return value;
  if (value.kind !== 'docio-image') {
    const { stop, next } = value.window;
    requireValue((stop === 'end') === (next === null) && (next?.limit === undefined || positive(next.limit) && value.lines.length <= next.limit),
      'Invalid reading window.');
    requireValue(!value.source || value.path === value.source.displayPath, 'Invalid reading path.');
  }
  requireValue(!value.versionHistoryHelp || value.sourceChanged, 'Version history guidance requires a source change.');
  for (const note of value.notes) {
    const validUnits = !note.units || (note.scope === 'unit' && !note.unit
      && note.units.indices.length >= 2
      && note.units.indices.every((index, i, list) => positive(index) && (i === 0 || index > list[i - 1]!)));
    requireValue((note.count === undefined || count(note.count))
      && (!note.unit || (note.scope === 'unit' && positive(note.unit.index)))
      && validUnits, 'Invalid document note count or unit.');
  }
  if (value.kind === 'docio-view') {
    assertView(value);
    if (value.source) value.groups.forEach(validateDetails);
    return value;
  }
  if (value.kind === 'docio-image') {
    requireValue(value.images.length >= 1, 'Document image result requires at least one image.');
    requireValue(value.dpi === undefined || positive(value.dpi), 'Invalid document image DPI.');
    requireValue(value.unitTotal === undefined || positive(value.unitTotal), 'Invalid document image unit total.');
    requireValue(value.source.version === undefined || positive(value.source.version), 'Invalid document source version.');
    const expectedRoot = value.source.versionRoot ?? resourceUri(value.source.mount, '');
    requireValue(value.root === expectedRoot, 'Document root does not identify the image reading.');
    const checkImageAddress = (uri: string) => {
      const { mount, version } = parseResourceUri(uri);
      requireValue(value.source.mount === mount, 'Document source and resource mount do not match.');
      requireValue((version === undefined || value.source.version === version)
        && value.source.versionRoot === (version === undefined ? undefined : resourceUri(mount, '', version)),
      'Document source and resource version do not match.');
    };
    if (value.panels) {
      requireValue(value.panels.length >= 2 && value.images.length === 1 && value.images[0]!.resourceUri === value.root
        && value.dpi === undefined, 'Invalid image overview.');
      for (const panel of value.panels) checkImageAddress(panel.resourceUri);
    }
    for (const item of value.images) {
      checkImageAddress(item.resourceUri);
      requireValue((item.label.evidence === 'overview') === !!value.panels, 'Missing overview panels.');
      requireValue(item.label.format === value.source.format && (item.label.index === undefined || positive(item.label.index))
        && (item.label.total === undefined || (positive(item.label.total) && (item.label.index ?? 1) <= item.label.total)),
      'Invalid document image label.');
      requireValue(positive(item.image.bytes) && positive(item.image.width) && positive(item.image.height),
        'Document image dimensions or byte length are invalid.');
    }
    return value;
  }
  const { mount, route, version } = parseResourceUri(value.resourceUri);
  requireValue(value.source.mount === mount, 'Document source and resource mount do not match.');
  requireValue((value.source.version === undefined || positive(value.source.version))
    && (version === undefined || value.source.version === version) && value.source.versionRoot ===
    (version === undefined ? undefined : resourceUri(mount, '', version)), 'Document source and resource version do not match.');
  requireValue(value.route === route && value.root === (value.source.versionRoot ?? resourceUri(mount, '')),
    'Document root and route do not identify the reading.');
  validateDetails(value);
  if (value.kind !== 'docio-text') {
    assertSparseNavigation(value);
    return value;
  }
  requireValue(positive(value.offset) && value.offset <= value.totalLines + 1, 'Invalid document line bounds.');
  const next = value.offset + value.lines.length;
  requireValue(next <= value.totalLines + 1 && (value.lines.length > 0 || value.offset > value.totalLines),
    'Document text window does not make progress.');
  if (value.units) {
    const units = value.units;
    requireValue(Number.isSafeInteger(units.total) && units.total >= 0, 'Invalid reading unit count.');
    let end = value.offset - 1;
    for (const span of units.spans) {
      requireValue(positive(span.unit) && span.unit <= units.total && span.startLine > end
        && span.endLine >= span.startLine && span.endLine < next
        && (!units.exact || span.startLine === end + 1), 'Invalid reading unit spans.');
      end = span.endLine;
    }
    requireValue(!units.exact || end === next - 1, 'Exact reading units must cover the full window.');
  }
  let spanCursor = 0;
  for (const [i, line] of value.lines.entries()) {
    requireValue(line.number === value.offset + i, 'Document text lines must be contiguous.');
    let lineUnit: { kind: string; index: number } | undefined = value.part;
    if (!lineUnit && value.units) {
      while (value.units.spans[spanCursor] && value.units.spans[spanCursor]!.endLine < line.number) spanCursor++;
      const span = value.units.spans[spanCursor];
      if (span && span.startLine <= line.number) lineUnit = { kind: value.units.kind, index: span.unit };
    }
    requireValue((!line.unit || positive(line.unit.index)) && validStructuredCells(line.cells)
      && validLineMarker(line.marker, line.text, lineUnit, 'body'), 'Invalid reading line marker.');
  }
  requireValue(validRepetitions(value), 'Invalid reading repetition.');
  const following = value.window.next;
  if (next > value.totalLines) {
    requireValue(value.window.stop === 'end' && following === null, 'Invalid end of reading.');
  } else {
    requireValue(value.window.stop !== 'end' && following && following.lines === next + '-'
      && following.file_path === readingContinuationUri(value),
    'Invalid document continuation.');
  }
  let previous = 0;
  for (const line of value.context?.lines ?? []) {
    requireValue(positive(line.number) && line.number > previous && line.number < value.offset,
      'Context lines must precede the current window.');
    requireValue(validLineMarker(line.marker, line.text, value.part, 'context'),
      'Invalid context line marker.');
    previous = line.number;
  }
  return value;
}
