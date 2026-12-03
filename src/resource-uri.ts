import { DocumentError } from './errors.js';

export interface ParsedResourceUri {
  mount: string;
  route: string;
  recalculate?: boolean;
}

const INDEX = String.raw`[1-9]\d*`;
const CELL = String.raw`[A-Z]+[1-9]\d*`;
const RANGE = `${CELL}-${CELL}`;

function alternatives(...names: string[]): string {
  return names.map(name => name.replaceAll('.', String.raw`\.`)).join('|');
}

function routePattern(body: string): RegExp {
  return new RegExp(`^${body}$`);
}

const BINARY_LEAVES = [
  String.raw`(?:meta|data|source-map|coverage)\.json`,
  String.raw`(?:reading|index|diagnostics)\.txt`,
  String.raw`issues\.(?:txt|jsonl)`,
  String.raw`review\/(?:reading\.txt|changes\.json)`,
].join('|');

const WORD_STORIES = alternatives('headers', 'footers', 'footnotes', 'endnotes', 'comments', 'textboxes');
const WORD_OBJECTS = alternatives(
  'paragraphs', 'tables', 'equations', 'pictures', 'objects', 'symbols', 'fields', 'field-fragments', 'links', 'texts', 'opaque',
  'revisions', 'controls', 'bookmarks', 'notes', 'textboxes',
);
const WORD_OBJECT_LEAVES = alternatives(
  'reading.txt', 'data.json', 'source.xml', 'grid.txt', 'table.html', 'latex.txt', 'candidate.txt', 'preview.png',
  'recovery.txt', 'payload.bin',
);
const WORD_STORY = String.raw`(?:binary\/)?(?:body|(?:${WORD_STORIES})\/-?\d+)`;
const WORD_NESTED = String.raw`(?:\/(?:symbols\/${INDEX}|cells\/(?:r${INDEX}c${INDEX}|${INDEX})))?`;
const WORD_OBJECT = String.raw`(?:${WORD_OBJECTS})\/${INDEX}${WORD_NESTED}\/(?:${WORD_OBJECT_LEAVES})`;

const SHEET_LEAVES =
  String.raw`(reading\.txt|data\.json|ranges\/${RANGE}\/(grid\.txt|data\.json)|cells\/${CELL}\.json)`;
const SHEET = String.raw`sheets\/s${INDEX}\/${SHEET_LEAVES}`;
const IMAGE_OWNER = String.raw`(?:pages\/${INDEX}|slides\/${INDEX}|sheets\/s${INDEX}\/ranges\/${RANGE})`;

export const RESOURCE_ROUTES: readonly RegExp[] = [
  /^(meta|data|source-map|coverage|page-index|manifest|diagnostics|compatibility-audit)\.json$/,
  /^issues\.(txt|jsonl)$/,
  /^original\.(docx|doc)$/,
  /^normalization\/(report\.json|source\.docx)$/,
  /^legacy\/objects\/[1-9]\d*\/(data\.json|latex\.txt|recovery\.txt)$/,
  /^legacy\/fields\/(?:index\.txt|reading\.txt|data\.json|[1-9]\d*\/(?:reading\.txt|latex\.txt|data\.json))$/,
  routePattern(String.raw`binary\/(?:${BINARY_LEAVES})`),
  /^layout\/(index\.txt|recovery\.txt|meta\.json|pages\/[1-9]\d*\/(image\.png|native\.txt|reading\.txt))$/,
  /^review\/(reading\.txt|changes\.json)$/,
  /^(headings|sections)\/[1-9]\d*\/(reading\.txt|meta\.json)$/,
  routePattern(String.raw`${WORD_STORY}\/(?:reading\.txt|${WORD_OBJECT})`),
  /^(reading|index|diagnostics)\.txt$/,
  routePattern(String.raw`recalculated\/(reading\.txt|${SHEET})`),
  /^pages\/[1-9]\d*\/(reading|native|structured)\.txt$/,
  /^(pages\/[1-9]\d*|slides\/[1-9]\d*|body)\/tables\/[1-9]\d*\/(grid\.txt|data\.json|table\.html)$/,
  /^(pages\/[1-9]\d*|slides\/[1-9]\d*|body)\/figures\/[1-9]\d*\/(text\.txt|meta\.json|image\.png)$/,
  /^slides\/[1-9]\d*\/figures\/[1-9]\d*\/(document-meta\.json|image\.(jpg|gif|webp))$/,
  /^slides\/[1-9]\d*\/(reading|notes|diagnostics)\.txt$/,
  /^slides\/[1-9]\d*\/(data|source-map|compatibility-audit)\.json$/,
  /^(?:slides\/[1-9]\d*\/)?embedded-documents\/(?:index\.txt|data\.json)$/,
  routePattern(SHEET),
  routePattern(String.raw`${IMAGE_OWNER}\/(?:renders\/${INDEX}\/)?image\.png`),
  /^pages\/[1-9]\d*\/(source-map|data|diagnostics|page-index|manifest)\.json$/,
  /^pages\/[1-9]\d*\/diagnostics\.txt$/,
];

const RECALCULATE_QUERY = /^recalculate=(true|false)$/;
const FORBIDDEN_URI_CHARACTERS = /[?#\\\x00-\x20]/;
const FORBIDDEN_MOUNT_CHARACTERS = /[/\\\x00-\x1f\x7f]/;
const URI_PATTERN = /^docio:\/\/([^/]+)(?:\/(.*))?$/;
const MAX_URI_LENGTH = 2048;
const DEFAULT_ROUTE = 'reading.txt';

function invalidUri(message: string): DocumentError {
  return new DocumentError('DOCUMENT_INVALID_URI', message);
}

function splitRecalculateQuery(uri: unknown): { uri: unknown; recalculate: boolean } {
  if (typeof uri !== 'string' || !uri.includes('?')) {
    return { uri, recalculate: false };
  }
  const parts = uri.split('?');
  if (parts.length !== 2 || !RECALCULATE_QUERY.test(parts[1]!)) {
    throw invalidUri('Only ?recalculate=true or ?recalculate=false is supported.');
  }
  return { uri: parts[0], recalculate: parts[1] === 'recalculate=true' };
}

function decodeMount(encoded: string): string {
  try {
    return decodeURIComponent(encoded);
  } catch {
    throw invalidUri('Invalid document alias encoding.');
  }
}

function isValidMount(mount: string): boolean {
  return Boolean(mount) && !FORBIDDEN_MOUNT_CHARACTERS.test(mount) && mount !== '.' && mount !== '..';
}

export function isResourceRoute(route: string): boolean {
  if (route.split('/').some(part => !part || part === '.' || part === '..')) {
    return false;
  }
  return RESOURCE_ROUTES.some(pattern => pattern.test(route));
}

export function parseResourceUri(input: unknown): ParsedResourceUri {
  const { uri, recalculate } = splitRecalculateQuery(input);
  if (typeof uri !== 'string' || uri.length > MAX_URI_LENGTH || FORBIDDEN_URI_CHARACTERS.test(uri)) {
    throw invalidUri('Invalid docio resource URI.');
  }
  const match = URI_PATTERN.exec(uri);
  const mount = decodeMount(match?.[1] ?? '');
  const route = match?.[2] || DEFAULT_ROUTE;
  if (!match || !isValidMount(mount) || !isResourceRoute(route)) {
    throw invalidUri('The docio URI is not a supported resource route.');
  }
  return { mount, route, ...(recalculate ? { recalculate: true } : {}) };
}

const UNENCODED_SUB_DELIMITERS = /[!'()*]/g;
const percentEncoded = (character: string) => `%${character.charCodeAt(0).toString(16).toUpperCase()}`;

export function encodeAlias(alias: string): string {
  return alias
    .replace(/[\x00-\x7f\s\p{C}]/gu, character => encodeURIComponent(character))
    .replace(UNENCODED_SUB_DELIMITERS, percentEncoded);
}

export function resourceUri(alias: string, route: string): string {
  const uri = `docio://${encodeAlias(alias)}/${route}`;
  parseResourceUri(uri);
  return uri;
}
