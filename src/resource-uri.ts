import { suggestCall } from './diagnostic-text.js';
import { mediaIndexRoute, mediaOriginalRoute } from './ooxml-media.js';
import { sheetReference } from './view/worksheet-reference.js';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError } from './errors.js';
import {
  workbookAuditRoute,
  workbookDetailRoute,
  workbookReadingRoute,
  workbookSelectionSidecarRoute,
} from './workbook-routes.js';

export type ResourceNodeLevel = 'A' | 'B' | 'C';
export type ResourceBasis = 'recalculated' | 'review' | 'binary';

export interface ParsedResourceUri {
  mount: string;
  route: string;
  version?: number;
  basis?: ResourceBasis;
  nodeLevel: ResourceNodeLevel;
  containerRoute?: string;
  imageRoute?: string;
  rootUri: string;
  canonicalUri: string;
}

export interface ParseResourceUriOptions {
  maxEmbeddedDepth?: number;
  preferImage?: boolean;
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
  String.raw`objects\/index\.txt`,
  String.raw`(?:data|source-map|diagnostics)\.json`,
  String.raw`(?:reading|index|issues)\.txt`,
  String.raw`review\/(?:reading\.txt|changes\.json)`,
  String.raw`fields\/(?:index\.txt|reading\.txt|data\.json|${INDEX}\/(?:reading\.txt|latex\.txt|data\.json))`,
  String.raw`storages\/${INDEX}\/(?:data\.json|latex\.txt|recovery\.txt)`,
].join('|');

const WORD_STORIES = alternatives('headers', 'footers', 'footnotes', 'endnotes', 'comments', 'textboxes');
const WORD_OBJECTS = alternatives(
  'paragraphs', 'tables', 'equations', 'figures', 'drawings', 'objects', 'symbols', 'fields', 'field-fragments', 'links', 'texts', 'unresolved',
  'revisions', 'controls', 'bookmarks', 'notes', 'textboxes',
);
const WORD_OBJECT_LEAVES = alternatives(
  'reading.txt', 'data.json', 'source.xml', 'grid.txt', 'table.html', 'latex.txt', 'candidate.txt',
  'recovery.txt', 'payload.bin', IMAGE_RESOURCE_LEAF,
);
const WORD_STORY = String.raw`(?:binary\/)?(?:body|(?:${WORD_STORIES})\/-?\d+)`;
const WORD_NESTED = String.raw`(?:\/(?:symbols\/${INDEX}|cells\/(?:r${INDEX}c${INDEX}|${INDEX})))?`;
const WORD_OBJECT = String.raw`(?:${WORD_OBJECTS})\/${INDEX}${WORD_NESTED}\/(?:${WORD_OBJECT_LEAVES})`;

const IMAGE_OWNER = String.raw`(?:pages\/${INDEX}|slides\/${INDEX}|(?:recalculated\/)?sheets\/${INDEX}(?:\/ranges\/${RANGE})?)`;

export const RESOURCE_ROUTES: readonly RegExp[] = [
  routePattern(VERSION_HISTORY_ROUTE),
  mediaIndexRoute, mediaOriginalRoute,
  /^(reading|index|issues|bookmarks|forms|comments|links)\.txt$/,
  /^structure\.json$/,
  /^(data|source-map|diagnostics|provenance)\.json$/,
  /^original\.(doc|docx|ppt|pptx|xls|xlsx|pdf|epub|azw3|mobi)$/,
  /^objects\/index\.txt$/,
  /^review\/(reading\.txt|changes\.json)$/,
  routePattern(String.raw`layout\/(?:index\.txt|recovery\.txt|meta\.json|pages\/${INDEX}\/(?:${IMAGE_RESOURCE_LEAF_PATTERN}|reading\.txt|native\.txt|diagnostics\.json))`),
  routePattern(String.raw`binary\/(?:${BINARY_LEAVES})`),
  routePattern(String.raw`${WORD_STORY}\/(?:reading\.txt|${WORD_OBJECT})`),
  /^sections\/[1-9]\d*\/(reading\.txt|meta\.json)$/,
  /^recalculated\/(?:reading\.txt|index\.txt|issues\.txt|diagnostics\.json|source-map\.json|data\.json)$/,
  /^pages\/[1-9]\d*\/figures\/index\.txt$/,
  /^pages\/[1-9]\d*\/((?:reading|comments|links|forms)\.txt|source-map\.json|data\.json|diagnostics\.json)$/,
  /^slides\/[1-9]\d*\/((?:reading|comments|links)\.txt|notes\.txt|source-map\.json|data\.json|diagnostics\.json)$/,
  /^(?:slides\/[1-9]\d*|body)\/tables\/[1-9]\d*\/(grid\.txt|data\.json|table\.html)$/,
  routePattern(String.raw`(?:pages\/${INDEX}|slides\/${INDEX}|body|(?:recalculated\/)?sheets\/${INDEX})\/figures\/${INDEX}\/(?:meta\.json|${IMAGE_RESOURCE_LEAF_PATTERN})`),
  /^embedded-documents\/[1-9]\d*\/reading\.txt$/,
  /^(?:slides\/[1-9]\d*\/)?embedded-documents\/(?:index\.txt|data\.json)$/,
  workbookAuditRoute,
  workbookReadingRoute,
  workbookDetailRoute,
  workbookSelectionSidecarRoute,
  routePattern(String.raw`${IMAGE_OWNER}\/${IMAGE_RESOURCE_LEAF_PATTERN}`),
];

const FORBIDDEN_CONTROL = /[\\\x00-\x1f\x7f]/;
const FORBIDDEN_MOUNT_CHARACTERS = /[/\\\x00-\x1f\x7f\p{Cs}]/u;
const SCHEME = 'docio://';
const EMBEDDED_DIRECTORY = 'embedded';
const VERSION = /^[1-9]\d*$/u;
const MAX_URI_LENGTH = 2048;
const DEFAULT_ROUTE = 'reading.txt';
const BASIS_SET = new Set<ResourceBasis>(['recalculated', 'review', 'binary']);

const RENDERABLE_CONTAINERS: readonly RegExp[] = [
  routePattern(String.raw`pages\/${INDEX}`),
  routePattern(String.raw`slides\/${INDEX}`),
  routePattern(String.raw`(?:recalculated\/)?sheets\/${INDEX}(?:\/ranges\/${RANGE})?`),
  routePattern(String.raw`layout\/pages\/${INDEX}`),
];

const FIGURE_CONTAINER = routePattern(String.raw`(?:pages\/${INDEX}|slides\/${INDEX}|(?:recalculated\/)?sheets\/${INDEX}|${WORD_STORY})\/figures\/${INDEX}`);
const TABLE_CONTAINER = routePattern(String.raw`(?:slides\/${INDEX}|${WORD_STORY})\/tables\/${INDEX}`);
const EQUATION_CONTAINER = routePattern(String.raw`${WORD_STORY}\/equations\/${INDEX}`);
const WORD_OBJECT_CONTAINER = routePattern(String.raw`${WORD_STORY}\/(?:${WORD_OBJECTS})\/${INDEX}${WORD_NESTED}`);
const WORD_STORY_CONTAINER = routePattern(WORD_STORY);
const SECTION_CONTAINER = routePattern(String.raw`sections\/${INDEX}`);
const BINARY_FIELD_CONTAINER = routePattern(String.raw`binary\/fields\/${INDEX}`);
const BINARY_STORAGE_CONTAINER = routePattern(String.raw`binary\/storages\/${INDEX}`);
const INDEX_CONTAINER = routePattern(String.raw`(?:embedded-documents|slides\/${INDEX}\/embedded-documents|layout|binary\/fields|(?:binary\/)?objects)`);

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

export function embeddedResourceMount(parentMount: string, filename: string, maxDepth = DEFAULT_CONFIG.maxEmbeddedDepth): string {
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

const UNENCODED_SUB_DELIMITERS = /[!'()*]/g;
const percentEncoded = (character: string) => `%${character.charCodeAt(0).toString(16).toUpperCase()}`;

export function encodeAlias(alias: string): string {
  return alias
    .replace(/[\x00-\x7f\s\p{C}]/gu, character => encodeURIComponent(character))
    .replace(UNENCODED_SUB_DELIMITERS, percentEncoded);
}

function mountRootUri(mountParts: string[], version?: number, basis?: ResourceBasis): string {
  const base = `${SCHEME}${mountParts.map(encodeAlias).join('/')}${version === undefined ? '' : `/${VERSION_HISTORY_ROUTE}/${version}`}`;
  return basis ? `${base}/${basis}` : base;
}

function encodeSuggestedUri(raw: string): string {
  const body = raw.slice(SCHEME.length);
  const parts = body.split('/');
  const encoded: string[] = [];
  let index = 0;
  const encodeMountPart = (segment: string) => {
    try {
      return encodeAlias(decodeURIComponent(segment));
    } catch {
      return encodeAlias(segment);
    }
  };
  if (parts.length > 0) {
    encoded.push(encodeMountPart(parts[0]!));
    index = 1;
    while (parts[index] === EMBEDDED_DIRECTORY && index + 1 < parts.length) {
      encoded.push(EMBEDDED_DIRECTORY, encodeMountPart(parts[index + 1]!));
      index += 2;
    }
  }
  for (let i = index; i < parts.length; i++) {
    if (parts[i]) encoded.push(parts[i]!);
  }
  return `${SCHEME}${encoded.join('/')}`;
}

function resolveContainerRoute(candidate: string): { defaultRoute: string; imageRoute?: string } | undefined {
  if (RENDERABLE_CONTAINERS.some(pattern => pattern.test(candidate))) {
    return { defaultRoute: `${candidate}/reading.txt`, imageRoute: `${candidate}/${IMAGE_RESOURCE_LEAF}` };
  }
  if (FIGURE_CONTAINER.test(candidate)) {
    return { defaultRoute: `${candidate}/${IMAGE_RESOURCE_LEAF}`, imageRoute: `${candidate}/${IMAGE_RESOURCE_LEAF}` };
  }
  if (TABLE_CONTAINER.test(candidate)) {
    return { defaultRoute: `${candidate}/grid.txt` };
  }
  if (EQUATION_CONTAINER.test(candidate)) {
    return { defaultRoute: `${candidate}/latex.txt` };
  }
  if (BINARY_STORAGE_CONTAINER.test(candidate)) {
    return { defaultRoute: `${candidate}/data.json` };
  }
  if (BINARY_FIELD_CONTAINER.test(candidate) || SECTION_CONTAINER.test(candidate)
    || WORD_STORY_CONTAINER.test(candidate) || WORD_OBJECT_CONTAINER.test(candidate)) {
    return { defaultRoute: `${candidate}/reading.txt` };
  }
  if (INDEX_CONTAINER.test(candidate)) {
    return { defaultRoute: `${candidate}/index.txt` };
  }
  return undefined;
}

export function figureImageRoute(route: string): string | undefined {
  const owner = route.slice(0, route.lastIndexOf('/'));
  return FIGURE_CONTAINER.test(owner) ? owner + '/' + IMAGE_RESOURCE_LEAF : undefined;
}

function classifyInvalidRoute(
  routeParts: string[],
  mountParts: string[],
  version: number | undefined,
  basis: ResourceBasis | undefined,
): never {
  const baseRoot = mountRootUri(mountParts, version, basis);
  if (version !== undefined && routeParts[0] === EMBEDDED_DIRECTORY && routeParts[1]) {
    const listUri = `${mountRootUri(mountParts, version)}/embedded-documents/index.txt`;
    throw invalidUri(suggestCall('read', 'embedded documents belong to the mount before /versions/',
      { file_path: listUri }, 'See embedded-documents/index.txt'));
  }
  const sheetBase = routeParts[0] === 'recalculated' ? routeParts.slice(1) : routeParts;
  if (sheetBase[0] === 'sheets' && sheetBase[1] && !VERSION.test(sheetBase[1])) {
    const rawName = decodeSegment(sheetBase[1]);
    const sheetRoot = mountRootUri(mountParts, version, routeParts[0] === 'recalculated' ? 'recalculated' : undefined);
    throw invalidUri(suggestCall('read', 'worksheet routes take a 1-based integer index',
      { file_path: sheetRoot, range: sheetReference(rawName) }, 'Select sheets by name with range on the root URI'));
  }
  throw invalidUri(suggestCall('read', 'Unsupported docio resource route',
    { file_path: `${baseRoot}/index.txt` }, 'See index.txt'));
}

export function parseResourceUri(uri: unknown, options: ParseResourceUriOptions = {}): ParsedResourceUri {
  if (typeof uri !== 'string' || !uri.startsWith(SCHEME) || uri.length > MAX_URI_LENGTH) {
    throw invalidUri('Invalid docio resource URI.');
  }
  if (/[?#]/.test(uri)) {
    const suggested = encodeSuggestedUri(uri);
    throw invalidUri(suggestCall('read', '"#" and "?" in document aliases must be percent-encoded',
      { file_path: suggested }, 'Use %23 and %3F'));
  }
  if (FORBIDDEN_CONTROL.test(uri)) {
    throw invalidUri('Invalid docio resource URI.');
  }
  const maxDepth = options.maxEmbeddedDepth ?? DEFAULT_CONFIG.maxEmbeddedDepth;
  const rawParts = uri.slice(SCHEME.length).split('/');
  const mount = [decodeSegment(rawParts[0]!)];
  let index = 1;
  while (rawParts[index] === EMBEDDED_DIRECTORY) {
    const child = rawParts[index + 1];
    if (child === undefined || child === '') {
      throw invalidUri('Invalid embedded document mount.');
    }
    mount.push(EMBEDDED_DIRECTORY, decodeSegment(child));
    index += 2;
  }
  if (!validMount(mount)) {
    throw invalidUri('Invalid document mount.');
  }
  const depth = (mount.length - 1) / 2;
  if (depth > maxDepth) {
    throw invalidUri(`Embedded document nesting depth ${depth} exceeds the configured limit of ${maxDepth}.`);
  }
  const tail = rawParts.slice(index).filter(segment => segment.length > 0);
  if (tail.some(segment => /\s/.test(segment))) {
    throw invalidUri('Invalid docio resource URI.');
  }
  let routeOffset = 0;
  let version: number | undefined;
  if (tail[0] === VERSION_HISTORY_ROUTE) {
    const segment = tail[1];
    if (segment === undefined) {
      const mountKey = mount.join('/');
      const rootUri = mountRootUri(mount);
      return {
        mount: mountKey,
        route: VERSION_HISTORY_ROUTE,
        nodeLevel: 'C',
        rootUri,
        canonicalUri: `${rootUri}/${VERSION_HISTORY_ROUTE}`,
      };
    }
    version = Number(segment);
    if (!VERSION.test(segment) || !Number.isSafeInteger(version)) {
      throw invalidUri('Invalid document version.');
    }
    routeOffset = 2;
  }
  const routeParts = tail.slice(routeOffset);
  if (routeParts.length === 0) {
    const mountKey = mount.join('/');
    const rootUri = mountRootUri(mount, version);
    return {
      mount: mountKey,
      route: DEFAULT_ROUTE,
      ...(version !== undefined ? { version } : {}),
      nodeLevel: 'A',
      rootUri,
      canonicalUri: rootUri,
    };
  }
  if (version !== undefined && routeParts.length === 1 && routeParts[0] === VERSION_HISTORY_ROUTE) {
    const historyUri = `${mountRootUri(mount)}/${VERSION_HISTORY_ROUTE}`;
    throw invalidUri(suggestCall('read', 'Version history belongs to the document mount without /versions/N',
      { file_path: historyUri }, 'Read versions on the mount'));
  }
  const firstSegment = routeParts[0]!;
  const basis = BASIS_SET.has(firstSegment as ResourceBasis) ? firstSegment as ResourceBasis : undefined;
  if (basis && routeParts.length === 1) {
    const mountKey = mount.join('/');
    const rootUri = mountRootUri(mount, version, basis);
    return {
      mount: mountKey,
      route: `${basis}/${DEFAULT_ROUTE}`,
      ...(version !== undefined ? { version } : {}),
      basis,
      nodeLevel: 'A',
      rootUri,
      canonicalUri: rootUri,
    };
  }
  const joined = routeParts.join('/');
  const container = resolveContainerRoute(joined);
  if (container) {
    const selectedRoute = options.preferImage && container.imageRoute ? container.imageRoute : container.defaultRoute;
    const mountKey = mount.join('/');
    const rootUri = mountRootUri(mount, version, basis);
    return {
      mount: mountKey,
      route: selectedRoute,
      ...(version !== undefined ? { version } : {}),
      ...(basis ? { basis } : {}),
      nodeLevel: 'B',
      containerRoute: joined,
      ...(container.imageRoute ? { imageRoute: container.imageRoute } : {}),
      rootUri,
      canonicalUri: `${mountRootUri(mount, version)}/${selectedRoute}`,
    };
  }
  const route = canonicalImageRoute(joined);
  if (!isResourceRoute(route)) {
    classifyInvalidRoute(routeParts, mount, version, basis);
  }
  const mountKey = mount.join('/');
  const rootUri = mountRootUri(mount, version, basis);
  return {
    mount: mountKey,
    route,
    ...(version !== undefined ? { version } : {}),
    ...(basis ? { basis } : {}),
    nodeLevel: 'C',
    rootUri,
    canonicalUri: `${mountRootUri(mount, version)}/${route}`,
  };
}

export function resourceUri(mount: string, route: string, version?: number): string {
  const parts = mount.split('/');
  if (!validMount(parts)) throw invalidUri('Invalid document mount.');
  const root = mountRootUri(parts, version);
  if (!route) return root;
  const normalizedRoute = route === `${VERSION_HISTORY_ROUTE}/` ? VERSION_HISTORY_ROUTE : canonicalImageRoute(route);
  const uri = version === undefined && parts.length > 1 && normalizedRoute === DEFAULT_ROUTE
    ? root
    : `${root}/${normalizedRoute}`;
  const parsed = parseResourceUri(uri);
  if (parsed.mount !== mount || parsed.version !== version) {
    throw invalidUri('The resource route must identify a leaf within its document.');
  }
  return uri;
}

export function readingContinuationUri({ resourceUri: uri, route, source }: {
  resourceUri: string; route: string; source: { mount: string; version?: number };
}) {
  return source.version === undefined || route === VERSION_HISTORY_ROUTE ? uri : resourceUri(source.mount, route, source.version);
}
