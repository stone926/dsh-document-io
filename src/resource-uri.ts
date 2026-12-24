import { suggestCall } from './diagnostic-text.js';
import { mediaIndexRoute, mediaOriginalRoute } from './image/media-containers.js';
import { DEFAULT_CONFIG } from './config.js';
import { DocumentError } from './errors.js';
import { parseWorksheetRoute } from './xlsx/workbook-routes.js';

export type ResourceNodeLevel = 'A' | 'B' | 'C';
export type SourceBasis = 'recalculated';
export type ContentBasis = 'hidden' | 'all';
export type ContentMode = 'visible' | ContentBasis;
export type ResourceBasis = SourceBasis | ContentBasis;

export interface ParsedResourceUri {
  mount: string;
  route: string;
  version?: number;
  basis?: ResourceBasis;
  sourceBasis?: SourceBasis;
  contentBasis?: ContentBasis;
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

export function splitRouteBases(route: string): { sourceBasis?: SourceBasis; contentBasis?: ContentBasis; rest: string } {
  let rest = route;
  let sourceBasis: SourceBasis | undefined;
  let contentBasis: ContentBasis | undefined;
  if (rest.startsWith('recalculated/')) {
    sourceBasis = 'recalculated';
    rest = rest.slice('recalculated/'.length);
  }
  if (rest.startsWith('hidden/')) {
    contentBasis = 'hidden';
    rest = rest.slice('hidden/'.length);
  } else if (rest.startsWith('all/')) {
    contentBasis = 'all';
    rest = rest.slice('all/'.length);
  }
  return { ...(sourceBasis && { sourceBasis }), ...(contentBasis && { contentBasis }), rest };
}

export function contentModeFromRoute(route: string): ContentMode {
  return splitRouteBases(route).contentBasis ?? 'visible';
}

export function stripContentBasis(route: string): string {
  const { sourceBasis, rest } = splitRouteBases(route);
  return (sourceBasis ? sourceBasis + '/' : '') + rest;
}

export function withContentBasis(route: string, content: ContentMode): string {
  const { sourceBasis, rest } = splitRouteBases(route);
  const prefix = (sourceBasis ? sourceBasis + '/' : '') + (content === 'visible' ? '' : content + '/');
  return prefix + rest;
}

const INDEX = String.raw`[1-9]\d*`;

function alternatives(...names: string[]): string {
  return names.map(name => name.replaceAll('.', String.raw`\.`)).join('|');
}

function routePattern(body: string): RegExp {
  return new RegExp(`^${body}$`);
}

const WORD_STORIES = alternatives('headers', 'footers', 'footnotes', 'endnotes', 'comments', 'textboxes');
const WORD_OBJECTS = alternatives(
  'paragraphs', 'tables', 'equations', 'figures', 'drawings', 'objects', 'symbols', 'fields', 'field-fragments', 'links', 'texts', 'unresolved',
  'revisions', 'controls', 'bookmarks', 'notes', 'textboxes',
);
const STORY = `stories/(?:${WORD_STORIES})/-?\\d+`;
const WORD_OWNER = `(?:${STORY}/)?`;
const WORD_OBJECT = `(?:body|(?:${WORD_STORIES})/-?\\d+)/(?:${WORD_OBJECTS})/${INDEX}(?:/(?:symbols/${INDEX}|cells/(?:r${INDEX}c${INDEX}|${INDEX})))?`;
const PAGED = `(?:(?:layout/)?pages|slides)/${INDEX}`;
const FIGURE = `(?:(?:pages|slides)/${INDEX}/|(?:${STORY}/)?)figures/${INDEX}`;
const TABLE = `(?:slides/${INDEX}/|${WORD_OWNER})tables/${INDEX}`;
const AUDIT = String.raw`(?:ir|source-map|report)\.json`;

// Routes that support the cross-format hidden/ and all/ content bases.
const CONTENT_READING_ROUTE = routePattern(String.raw`(?:reading\.txt|(?:pages|slides|sections)/${INDEX}/reading\.txt)`);
const CONTENT_META_ROUTE = routePattern(String.raw`meta/(?:(?:(?:pages|slides)/${INDEX}/)?${AUDIT}|sections/${INDEX}/report\.json)`);

const READING_ROUTES = [
  mediaIndexRoute, mediaOriginalRoute,
  /^(?:versions|original\.(?:docx?|pptx?|xlsx?|pdf|epub|azw3|mobi)|(?:recalculated\/)?(?:reading|index|issues)\.txt|(?:bookmarks|forms|comments|links)\.txt)$/,
  routePattern(String.raw`(?:${PAGED}/(?:reading\.txt|image\.png)|pages/${INDEX}/(?:forms\.txt|figures/index\.txt)|(?:slides|pages)/${INDEX}/(?:comments|links)\.txt|slides/${INDEX}/(?:notes|relations|timing)\.txt|slides/${INDEX}/tables/${INDEX}/image\.png)`),
  routePattern(String.raw`(?:${TABLE}/reading\.txt|${FIGURE}/image\.png|${WORD_OWNER}equations/${INDEX}/(?:latex\.txt|image\.png)|${WORD_OWNER}drawings/${INDEX}/(?:reading\.txt|image\.png)|(?:${STORY}|sections/${INDEX})/reading\.txt)`),
  routePattern(String.raw`(?:(?:slides/${INDEX}/)?embedded/index\.txt|embedded/${INDEX}/reading\.txt|layout/(?:index|recovery)\.txt|binary/fields/(?:index\.txt|reading\.txt|${INDEX}/(?:reading|latex)\.txt))`),
];

// Match relative to the basis, keeping the same evidence shape for each projection.
const META_ROUTES = [
  routePattern(String.raw`meta/(?:(?:(?:pages|slides)/${INDEX}/)?${AUDIT}|sections/${INDEX}/report\.json|layout/pages/${INDEX}/(?:native\.txt|report\.json))`),
  routePattern(String.raw`meta/(?:${TABLE}/(?:record\.json|table\.html)|${FIGURE}/record\.json)`),
  routePattern(String.raw`meta/objects/(?:index\.txt|${WORD_OBJECT}/(?:record\.json|source\.xml|payload\.bin)|binary/(?:fields(?:/${INDEX})?/record\.json|storages/${INDEX}/(?:record\.json|latex\.txt)))`),
];

export function isMetaRoute(route: string) {
  return /^(?:recalculated\/)?(?:(?:hidden|all)\/)?meta\//u.test(route);
}

const FORBIDDEN_CONTROL = /[\\\x00-\x1f\x7f]/;
const FORBIDDEN_MOUNT_CHARACTERS = /[/\\\x00-\x1f\x7f\p{Cs}]/u;
const SCHEME = 'docio://';
const EMBEDDED_DIRECTORY = 'embedded';
const VERSION = /^[1-9]\d*$/u;
const MAX_URI_LENGTH = 2048;
const DEFAULT_ROUTE = 'reading.txt';
const SOURCE_BASIS_SET = new Set<SourceBasis>(['recalculated']);
const CONTENT_BASIS_SET = new Set<ContentBasis>(['hidden', 'all']);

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

function validWorksheetName(name: string): boolean {
  return validSegment(name) && !/[:*?\[\]]/u.test(name);
}

export function isResourceRoute(route: string): boolean {
  if (route.split('/').some(part => !part || part === '.' || part === '..')) return false;
  const sheet = parseWorksheetRoute(route);
  if (sheet) {
    if (sheet.contentBasis && sheet.kind !== 'reading' && sheet.kind !== 'sidecar') return false;
    try {
      return validWorksheetName(decodeURIComponent(sheet.selector));
    } catch {
      return false;
    }
  }
  const { sourceBasis, contentBasis, rest } = splitRouteBases(route);
  if (contentBasis) {
    if (!isMetaRoute(route)) return CONTENT_READING_ROUTE.test(rest);
    return CONTENT_META_ROUTE.test(rest);
  }
  if (!isMetaRoute(route)) return READING_ROUTES.some(pattern => pattern.test(route));
  if (sourceBasis === 'recalculated') return /^recalculated\/meta\/(?:report|ir|source-map)\.json$/u.test(route);
  return META_ROUTES.some(pattern => pattern.test(rest));
}

const UNENCODED_SUB_DELIMITERS = /[!'()*]/g;
const SAFE_ALIAS_PUNCTUATION = new Set(['!', "'", '(', ')', '*', '+']);
const percentEncoded = (character: string) => `%${character.charCodeAt(0).toString(16).toUpperCase()}`;

function encodeAlias(alias: string): string {
  return alias.replace(/[\x00-\x7f\s\p{C}]/gu, character =>
    SAFE_ALIAS_PUNCTUATION.has(character) ? character : encodeURIComponent(character),
  );
}

function mountRootUri(
  mountParts: string[],
  version?: number,
  sourceBasis?: SourceBasis,
  contentBasis?: ContentBasis,
): string {
  const base = `${SCHEME}${mountParts.map(encodeAlias).join('/')}${version === undefined ? '' : `/${VERSION_HISTORY_ROUTE}/${version}`}`;
  const suffixes = [sourceBasis, contentBasis].filter(Boolean);
  return suffixes.length ? `${base}/${suffixes.join('/')}` : base;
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
  if (isMetaRoute(candidate)) return;
  const image = candidate + '/' + IMAGE_RESOURCE_LEAF;
  const imageRoute = isResourceRoute(image) ? image : undefined;
  for (const leaf of ['index.txt', 'reading.txt', 'latex.txt', IMAGE_RESOURCE_LEAF]) {
    const defaultRoute = candidate + '/' + leaf;
    if (isResourceRoute(defaultRoute)) return { defaultRoute, imageRoute };
  }
}

// A short display name must round-trip through the same tool and basis.
export function displayRoute(route: string, tool: 'read' | 'read_image' = 'read'): string {
  const slash = route.lastIndexOf('/');
  if (slash < 1 || isMetaRoute(route)) return route;
  const parent = route.slice(0, slash);
  if (!['reading.txt', 'image.png', 'index.txt', 'latex.txt'].includes(route.slice(slash + 1))) return route;
  try {
    const result = parseResourceUri('docio://reference/' + parent, { preferImage: tool === 'read_image' });
    if (result.mount === 'reference' && result.version === undefined && result.route === route) return parent;
  } catch { /* A literal leaf is still a valid address. */ }
  return route;
}

export function figureImageRoute(route: string): string | undefined {
  const owner = route.slice(0, route.lastIndexOf('/')).replace(/^(recalculated\/)?meta\//u, '$1');
  const path = owner + '/' + IMAGE_RESOURCE_LEAF;
  if (/\/?figures\/[1-9]\d*$/u.test(owner) && isResourceRoute(path)) return path;
}

function classifyInvalidRoute(
  mountParts: string[],
  version: number | undefined,
  sourceBasis: SourceBasis | undefined,
): never {
  const baseRoot = mountRootUri(mountParts, version, sourceBasis);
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
  while (true) {
    // A version belongs to the mount immediately before it. A child starts a new version scope.
    const next = rawParts[index] === VERSION_HISTORY_ROUTE ? index + 2 : index;
    if (rawParts[next] !== EMBEDDED_DIRECTORY) break;
    const child = rawParts[next + 1];
    if (!child || child === 'index.txt' || (VERSION.test(child) && rawParts[next + 2] === 'reading.txt')) break;
    if (next !== index && (!VERSION.test(rawParts[index + 1]!) || !Number.isSafeInteger(Number(rawParts[index + 1])))) {
      throw invalidUri('Invalid document version.');
    }
    mount.push(EMBEDDED_DIRECTORY, decodeSegment(child));
    index = next + 2;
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

  // Parse optional sourceBasis (recalculated) and contentBasis (hidden|all).
  // Canonical order is <sourceBasis>/<contentBasis>; reversed order is normalized.
  let sourceBasis: SourceBasis | undefined;
  let contentBasis: ContentBasis | undefined;
  let basisCount = 0;
  while (basisCount < 2 && basisCount < routeParts.length) {
    const seg = routeParts[basisCount]!;
    if (SOURCE_BASIS_SET.has(seg as SourceBasis)) {
      if (sourceBasis) throw invalidUri('Duplicate source basis in docio URI.');
      sourceBasis = seg as SourceBasis;
      basisCount++;
    } else if (CONTENT_BASIS_SET.has(seg as ContentBasis)) {
      if (contentBasis) throw invalidUri('Duplicate content basis in docio URI.');
      contentBasis = seg as ContentBasis;
      basisCount++;
    } else {
      break;
    }
  }
  const canonicalPrefix: string[] = [];
  if (sourceBasis) canonicalPrefix.push(sourceBasis);
  if (contentBasis) canonicalPrefix.push(contentBasis);
  const restParts = routeParts.slice(basisCount);
  const basis: ResourceBasis | undefined = sourceBasis ?? contentBasis;
  if (basisCount > 0 && restParts.length === 0) {
    const mountKey = mount.join('/');
    const rootUri = mountRootUri(mount, version, sourceBasis, contentBasis);
    return {
      mount: mountKey,
      route: `${canonicalPrefix.join('/')}/${DEFAULT_ROUTE}`,
      ...(version !== undefined ? { version } : {}),
      ...(basis ? { basis } : {}),
      ...(sourceBasis ? { sourceBasis } : {}),
      ...(contentBasis ? { contentBasis } : {}),
      nodeLevel: 'A',
      rootUri,
      canonicalUri: rootUri,
    };
  }

  const normalizedParts = [...canonicalPrefix, ...restParts];
  const sheet = canonicalPrefix.length + Number(restParts[0] === 'meta');
  if (normalizedParts[sheet] === 'sheets' && normalizedParts[sheet + 1]) {
    const name = decodeSegment(normalizedParts[sheet + 1]!);
    if (!validWorksheetName(name)) throw invalidUri('Invalid worksheet name.');
    normalizedParts[sheet + 1] = encodeURIComponent(name).replace(UNENCODED_SUB_DELIMITERS, percentEncoded);
    if (normalizedParts[sheet + 2] === 'ranges' && normalizedParts[sheet + 3]) {
      normalizedParts[sheet + 3] = normalizedParts[sheet + 3]!.replace('-', ':');
    }
  }
  const joined = normalizedParts.join('/');
  const container = resolveContainerRoute(joined);
  if (container) {
    const selectedRoute = options.preferImage && container.imageRoute ? container.imageRoute : container.defaultRoute;
    const mountKey = mount.join('/');
    const rootUri = mountRootUri(mount, version, sourceBasis, contentBasis);
    return {
      mount: mountKey,
      route: selectedRoute,
      ...(version !== undefined ? { version } : {}),
      ...(basis ? { basis } : {}),
      ...(sourceBasis ? { sourceBasis } : {}),
      ...(contentBasis ? { contentBasis } : {}),
      nodeLevel: 'B',
      containerRoute: joined,
      ...(container.imageRoute ? { imageRoute: container.imageRoute } : {}),
      rootUri,
      canonicalUri: `${mountRootUri(mount, version)}/${selectedRoute}`,
    };
  }
  const route = canonicalImageRoute(joined);
  if (!isResourceRoute(route)) {
    classifyInvalidRoute(mount, version, sourceBasis);
  }
  const mountKey = mount.join('/');
  const rootUri = mountRootUri(mount, version, sourceBasis, contentBasis);
  return {
    mount: mountKey,
    route,
    ...(version !== undefined ? { version } : {}),
    ...(basis ? { basis } : {}),
    ...(sourceBasis ? { sourceBasis } : {}),
    ...(contentBasis ? { contentBasis } : {}),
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
  return parsed.canonicalUri;
}

export function readingContinuationUri({ resourceUri: uri, route, source }: {
  resourceUri: string; route: string; source: { mount: string; version?: number };
}) {
  return source.version === undefined || route === VERSION_HISTORY_ROUTE ? uri : resourceUri(source.mount, route, source.version);
}

export function sourceRootUri(
  source: { mount: string; version?: number; versionRoot?: string },
  versionHistory = false,
): string {
  return versionHistory
    ? resourceUri(source.mount, '')
    : (source.versionRoot ?? resourceUri(source.mount, '', source.version));
}
