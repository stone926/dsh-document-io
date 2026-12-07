import { DocumentError } from './errors.js';
import { workbookDetailRoute, workbookReadingRoute, workbookSelectionSidecarRoute } from './workbook-routes.js';

export interface ParsedResourceUri {
  mount: string;
  route: string;
  version?: number;
}

export const IMAGE_RESOURCE_LEAF = 'image.png';
export const IMAGE_RESOURCE_LEAF_PATTERN = alternatives(IMAGE_RESOURCE_LEAF);
export const VERSION_HISTORY_ROUTE = 'versions';
const IMAGE_LEAF_ALIASES = ['image', 'image.jpg', 'image.gif', 'image.webp', 'preview.png', 'preview.jpg'];

export function isImageResourceRoute(route: string): boolean {
  return route.endsWith(`/${IMAGE_RESOURCE_LEAF}`);
}

export function canonicalImageRoute(route: string): string {
  const slash = route.lastIndexOf('/');
  return slash >= 0 && IMAGE_LEAF_ALIASES.includes(route.slice(slash + 1))
    ? `${route.slice(0, slash + 1)}${IMAGE_RESOURCE_LEAF}` : route;
}

export function storedImageRoute(resources: Readonly<Record<string, unknown>>, route: string): string {
  if (Object.hasOwn(resources, route) || !isImageResourceRoute(route)) return route;
  const directory = route.slice(0, -IMAGE_RESOURCE_LEAF.length);
  return IMAGE_LEAF_ALIASES.map(leaf => directory + leaf)
    .find(candidate => Object.hasOwn(resources, candidate)) ?? route;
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
  'reading.txt', 'data.json', 'source.xml', 'grid.txt', 'table.html', 'latex.txt', 'candidate.txt',
  'recovery.txt', 'payload.bin', IMAGE_RESOURCE_LEAF,
);
const WORD_STORY = String.raw`(?:binary\/)?(?:body|(?:${WORD_STORIES})\/-?\d+)`;
const WORD_NESTED = String.raw`(?:\/(?:symbols\/${INDEX}|cells\/(?:r${INDEX}c${INDEX}|${INDEX})))?`;
const WORD_OBJECT = String.raw`(?:${WORD_OBJECTS})\/${INDEX}${WORD_NESTED}\/(?:${WORD_OBJECT_LEAVES})`;

const IMAGE_OWNER = String.raw`(?:pages\/${INDEX}|slides\/${INDEX}|sheets\/s${INDEX}(?:\/ranges\/${RANGE})?)`;

export const RESOURCE_ROUTES: readonly RegExp[] = [
  routePattern(VERSION_HISTORY_ROUTE),
  /^(meta|data|source-map|coverage|page-index|manifest|diagnostics|compatibility-audit)\.json$/,
  /^issues\.(txt|jsonl)$/,
  /^original\.(docx|doc)$/,
  /^normalization\/(report\.json|source\.docx)$/,
  /^legacy\/objects\/[1-9]\d*\/(data\.json|latex\.txt|recovery\.txt)$/,
  /^legacy\/fields\/(?:index\.txt|reading\.txt|data\.json|[1-9]\d*\/(?:reading\.txt|latex\.txt|data\.json))$/,
  routePattern(String.raw`binary\/(?:${BINARY_LEAVES})`),
  routePattern(String.raw`layout\/(?:index\.txt|recovery\.txt|meta\.json|pages\/${INDEX}\/(?:(?:renders\/${INDEX}\/)?${IMAGE_RESOURCE_LEAF_PATTERN}|native\.txt|reading\.txt))`),
  /^review\/(reading\.txt|changes\.json)$/,
  /^(headings|sections)\/[1-9]\d*\/(reading\.txt|meta\.json)$/,
  routePattern(String.raw`${WORD_STORY}\/(?:reading\.txt|${WORD_OBJECT})`),
  /^(reading|index|diagnostics)\.txt$/,
  /^recalculated\/reading\.txt$/,
  /^pages\/[1-9]\d*\/(reading|native|structured)\.txt$/,
  /^(pages\/[1-9]\d*|slides\/[1-9]\d*|body)\/tables\/[1-9]\d*\/(grid\.txt|data\.json|table\.html)$/,
  /^slides\/[1-9]\d*\/tables\/[1-9]\d*\/document\/(grid\.txt|data\.json|table\.html)$/,
  routePattern(String.raw`(?:pages\/${INDEX}|slides\/${INDEX}|body)\/figures\/${INDEX}\/(?:text\.txt|meta\.json|${IMAGE_RESOURCE_LEAF_PATTERN})`),
  /^slides\/[1-9]\d*\/figures\/[1-9]\d*\/document-meta\.json$/,
  /^slides\/[1-9]\d*\/(reading|notes|diagnostics)\.txt$/,
  /^slides\/[1-9]\d*\/(data|source-map|compatibility-audit)\.json$/,
  /^(?:slides\/[1-9]\d*\/)?embedded-documents\/(?:index\.txt|data\.json)$/,
  workbookReadingRoute,
  workbookDetailRoute,
  workbookSelectionSidecarRoute,
  routePattern(String.raw`${IMAGE_OWNER}\/(?:renders\/${INDEX}\/)?${IMAGE_RESOURCE_LEAF_PATTERN}`),
  /^pages\/[1-9]\d*\/(source-map|data|diagnostics|page-index|manifest)\.json$/,
  /^pages\/[1-9]\d*\/diagnostics\.txt$/,
];

const FORBIDDEN_URI_CHARACTERS = /[?#\\\x00-\x20]/;
const FORBIDDEN_MOUNT_CHARACTERS = /[/\\\x00-\x1f\x7f\p{Cs}]/u;
const SCHEME = 'docio://';
const EMBEDDED_DIRECTORY = 'embedded';
const VERSION = /^[1-9]\d*$/u;
const MAX_URI_LENGTH = 2048;
const DEFAULT_ROUTE = 'reading.txt';

function invalidUri(message: string): DocumentError {
  return new DocumentError('DOCUMENT_INVALID_URI', message);
}

function decodeSegment(encoded: string): string {
  try {
    return decodeURIComponent(encoded);
  } catch {
    throw invalidUri('Invalid document alias encoding.');
  }
}

function validSegment(segment: string): boolean {
  return Boolean(segment) && !FORBIDDEN_MOUNT_CHARACTERS.test(segment) && segment !== '.' && segment !== '..';
}

function validMount(parts: string[], maxDepth?: number): boolean {
  return parts.length % 2 === 1
    && (maxDepth === undefined || parts.length <= 1 + 2 * maxDepth)
    && parts.every((part, index) => index % 2 === 0 ? validSegment(part) : part === EMBEDDED_DIRECTORY);
}

export function isEmbeddedResourceMount(mount: string): boolean {
  return mount.includes('/') && validMount(mount.split('/'));
}

export function isPrivateResourceMount(mount: string): boolean {
  return /^r_[0-9a-f]{24}$/.test(mount);
}

export function embeddedResourceMount(parentMount: string, filename: string, maxDepth?: number): string {
  const parts = [...parentMount.split('/'), EMBEDDED_DIRECTORY, filename];
  if (!validMount(parts, maxDepth)) throw invalidUri('Invalid embedded document mount.');
  return parts.join('/');
}

export function isResourceRoute(route: string): boolean {
  if (route.split('/').some(part => !part || part === '.' || part === '..')) {
    return false;
  }
  return RESOURCE_ROUTES.some(pattern => pattern.test(route));
}

export function parseResourceUri(uri: unknown): ParsedResourceUri {
  if (typeof uri !== 'string' || !uri.startsWith(SCHEME) || uri.length > MAX_URI_LENGTH || FORBIDDEN_URI_CHARACTERS.test(uri)) {
    throw invalidUri('Invalid docio resource URI.');
  }
  const parts = uri.slice(SCHEME.length).split('/');
  const mount = [decodeSegment(parts[0]!)];
  let index = 1;
  while (parts[index] === EMBEDDED_DIRECTORY) {
    mount.push(EMBEDDED_DIRECTORY, decodeSegment(parts[index + 1] ?? ''));
    index += 2;
  }
  let version: number | undefined;
  let route: string | undefined;
  if (parts[index] === VERSION_HISTORY_ROUTE) {
    const segment = parts[index + 1];
    if (segment === undefined || (segment === '' && parts.length === index + 2)) {
      route = VERSION_HISTORY_ROUTE;
    } else {
      version = Number(segment);
      if (!VERSION.test(segment) || !Number.isSafeInteger(version)) throw invalidUri('Invalid document version.');
      index += 2;
    }
  }
  route ??= canonicalImageRoute(parts.slice(index).join('/') || DEFAULT_ROUTE);
  if (!validMount(mount) || !isResourceRoute(route) || (version !== undefined && route === VERSION_HISTORY_ROUTE)) {
    throw invalidUri('The docio URI is not a supported resource route.');
  }
  return { mount: mount.join('/'), route, ...(version !== undefined && { version }) };
}

const UNENCODED_SUB_DELIMITERS = /[!'()*]/g;
const percentEncoded = (character: string) => `%${character.charCodeAt(0).toString(16).toUpperCase()}`;

export function encodeAlias(alias: string): string {
  return alias
    .replace(/[\x00-\x7f\s\p{C}]/gu, character => encodeURIComponent(character))
    .replace(UNENCODED_SUB_DELIMITERS, percentEncoded);
}

export function resourceUri(mount: string, route: string, version?: number): string {
  const parts = mount.split('/');
  if (!validMount(parts)) throw invalidUri('Invalid document mount.');
  route = route === `${VERSION_HISTORY_ROUTE}/` ? VERSION_HISTORY_ROUTE : canonicalImageRoute(route);
  const root = `${SCHEME}${parts.map(encodeAlias).join('/')}${version === undefined ? '' : `/${VERSION_HISTORY_ROUTE}/${version}`}`;
  const uri = version === undefined && parts.length > 1 && route === DEFAULT_ROUTE ? root : `${root}/${route}`;
  const parsed = parseResourceUri(uri);
  if (parsed.mount !== mount || parsed.version !== version) throw invalidUri('The resource route must identify a leaf within its document.');
  return uri;
}
