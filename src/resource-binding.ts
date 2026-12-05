import { docReadingLimits } from './doc-reading-limits.js';
import type { ServiceArgs, SourceSnapshot } from './service-types.js';
import { DOC_FIELD_VISIBILITY_PREPARATION } from './service-types.js';
import type { ResourceState, ResourceSource, ReadingRecipe, BoundResource } from './resource-types.js';
import { readFile, rm } from 'node:fs/promises';
import { basename } from 'node:path';
import { parseResourceUri, hash, jsonBytes } from './resource-registry.js';
import { DocumentError, aborted } from './errors.js';
import { normalizeSelection } from './selection.js';
import { cursorSupplied, staleCursorMessage } from './reading-facts.js';
import { ebookHealth } from './ebook-reader.js';
import { isEbook, isPresentation, isWord, isWorkbook } from './document-formats.js';
import { ebookImageRoute, EBOOK_TEXT_BINDING_VERSION } from './ebook-image-cache.js';
import { fail } from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';
import { RECALCULATED_WORKBOOK, workbookDetailRoute, workbookReadingRoute, workbookSelectionSidecarRoute } from './workbook-routes.js';
import { isPdfDocumentLeaf, pdfPageTextLeaf } from './pdf-routes.js';
import { embeddedOfficeSource } from './embedded-office-resources.js';
import { isEmbeddedResourceMount, isImageResourceRoute, storedImageRoute } from './resource-uri.js';
import type { Selection } from './grid-types.js';

export const READING_VERSION = 'reading-v5.5.0-native';
export const WORD_READING_VERSION = 'word-source-graph-v35';
export const readingVersion = (format: string) => format === 'pdf' ? 'pdf-document-text-v4' : isWord(format) ? WORD_READING_VERSION : isWorkbook(format) ? 'workbook-node-v3' : isPresentation(format) ? 'presentation-node-v9' : isEbook(format) ? EBOOK_TEXT_BINDING_VERSION : READING_VERSION;
const officeInputPolicy = (format: string) => format === 'doc' ? DOC_FIELD_VISIBILITY_PREPARATION : 'source-content-1';
const usesSharedRoutes = (format: string) => format === 'pdf' || isWorkbook(format) || isPresentation(format);

const locationKind = (format: string) => format === 'pdf' ? 'pdf-page' : isEbook(format) ? 'ebook-section' : isWorkbook(format) ? 'worksheet' : isPresentation(format) ? 'slide' : 'structural';

export function slideReadingIndex(format: string, route: string): number | undefined {
  const match = isPresentation(format) && /^slides\/([1-9]\d*)\/(?:reading\.txt|embedded-documents\/(?:index\.txt|data\.json))$/.exec(route);
  const index = match ? Number(match[1]) : undefined;
  return Number.isSafeInteger(index) ? index : undefined;
}

export function pageImageIndex(format: string, route: string): number | undefined {
  const match = /^(pages|slides)\/([1-9]\d*)\/image$/.exec(route);
  const family = isPresentation(format) ? 'slides' : format === 'pdf' || isWorkbook(format) ? 'pages' : undefined;
  if (!match || match[1] !== family) return undefined;
  const index = Number(match[2]);
  return Number.isSafeInteger(index) ? index : undefined;
}

export function worksheetImageSelection(state: ResourceState, route: string): Selection | undefined {
  if (!isWorkbook(state.format)) return undefined;
  const match = /^sheets\/s([1-9]\d*)\/ranges\/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)\/image$/.exec(route);
  if (!match) return undefined;
  const [, index, start, end] = match;
  const sheet = state.workbook?.sheetNames[Number(index) - 1];
  if (!sheet) return undefined;
  return { sheet, range: start === end ? start! : `${start}:${end}` };
}

type ResourceBinding = Pick<DocumentResources, 'service' | 'config' | 'registry' | 'bind' | 'backendIdentity'>;
type BackendIdentity = Pick<DocumentResources, 'service' | 'config' | 'flights' | 'health'>;

export function sourceDto(state: ResourceState) { return { displayPath: state.source.embedding?.root.sourcePath ?? state.source.sourcePath,
  format: state.format, mount: state.alias ?? state.mount, locationKind: locationKind(state.format) }; }

export function materializesOnRead(format: string, route: string): boolean {
  if (format === 'pdf') return isPdfDocumentLeaf(route) || pdfPageTextLeaf(route) !== undefined;
  return slideReadingIndex(format, route) !== undefined
    || isWorkbook(format) && (route === `${RECALCULATED_WORKBOOK}reading.txt` || workbookDetailRoute.test(route) || workbookReadingRoute.test(route)
      || workbookSelectionSidecarRoute.test(route));
}

export async function resolveResource(owner: Pick<DocumentResources, 'registry'>, { uri, signal }: { uri: string; signal?: AbortSignal }) {
  const { mount, route } = parseResourceUri(uri);
  if (route === 'reading.txt') {
    const source = await owner.registry.workbookRootSource(mount, signal);
    if (source) return { ...(source.embedding?.root ?? source), format: 'xlsx', mount, route, resourceType: 'text' };
  }
  const state = ebookImageRoute(route) ? await owner.registry.loadImage(mount, route, signal) : await owner.registry.loadText(mount, route, signal);
  aborted(signal);
  if (mount !== state.alias) fail('INVALID_URI', 'Resources require their document alias.');
  const source = state.source.embedding?.root ?? state.source;
  if (route.startsWith(RECALCULATED_WORKBOOK) && state.format !== 'xlsx') fail('INVALID_ARGUMENT', 'Recalculation requires an XLSX workbook.');
  if (isWord(state.format)) {
    return {...source, format: state.format, mount, route, resourceType: isImageResourceRoute(route) ? 'image' : 'text'};
  }
  const image = pageImageIndex(state.format, route) !== undefined || worksheetImageSelection(state, route) !== undefined;
  const resource = state.resources[storedImageRoute(state.resources, route)];
  if (route !== 'reading.txt' && !resource && !image && !materializesOnRead(state.format, route)) {
    fail('RESOURCE_NOT_FOUND', 'The resource was not registered; use a returned reference.');
  }
  return { ...source, format: state.format, mount, route, resourceType: image || resource?.type === 'image' ? 'image' : 'text' };
}

async function rebindWord(owner: ResourceBinding, args: ServiceArgs, route: string): Promise<BoundResource | undefined> {
  if (!args.resourceUri || !isWord(args.format) || cursorSupplied(args.cursor)) return undefined;
  const { mount } = parseResourceUri(args.resourceUri);
  if (isEmbeddedResourceMount(mount)) return undefined;
  const fresh = await owner.bind({ ...args, resourceUri: undefined });
  if (!isWord(fresh.state.format) || fresh.state.alias !== mount) return undefined;
  fresh.args.resourceUri = owner.registry.uri(fresh.state.mount, route);
  return fresh;
}

export async function bindResource(owner: ResourceBinding, args: ServiceArgs, selectedText = false): Promise<BoundResource> {
  aborted(args.signal);
  const borrowed = owner.service.routedSnapshot?.(args.source);
  const snapshot = borrowed ?? await owner.service.snapshot(args.source, args.format, args.signal);
  try {
    let bytes: Buffer | undefined;
    const snapshotBytes = async () => bytes ??= await readFile(snapshot.file);
    let source: ResourceSource = { sourcePath: args.source.path, sourceIdentity: args.source.identity, sourceHash: snapshot.hash,
      scope: args.source.scope ?? 'host-private', world: args.source.world ?? 'host-private',
      ...(args.source.embedding && { embedding: args.source.embedding }) };
    let embedded = false;
    let state;
    if (args.resourceUri) {
      const parsed = parseResourceUri(args.resourceUri);
      try {
        state = args.intent === 'image' ? await owner.registry.loadImage(parsed.mount, parsed.route, args.signal)
          : selectedText ? await owner.registry.loadText(parsed.mount, parsed.route, args.signal) : await owner.registry.load(parsed.mount, args.signal);
      } catch (caught) {
        const code = (caught as { code?: string })?.code;
        const aliasMissing = code === 'ENOENT'
          || code === 'DOCUMENT_RESOURCE_NOT_FOUND' && (caught as { reason?: string }).reason === 'alias-not-registered';
        const rebound = aliasMissing || code === 'DOCUMENT_RESOURCE_EXPIRED' ? await rebindWord(owner, args, parsed.route) : undefined;
        if (rebound) return rebound;
        if (code === 'ENOENT') {
          throw new DocumentError('DOCUMENT_RESOURCE_EXPIRED', 'The resource alias is no longer registered; read the source to establish a new reading.', { stage: 'resource' });
        }
        throw caught;
      }
      if (parsed.mount !== state.alias) fail('INVALID_URI', 'Resources require their document alias.');
      const embedding = state.source.embedding;
      if (embedding) {
        const { root } = embedding;
        if (root.sourceIdentity !== source.sourceIdentity || root.world !== source.world) {
          fail('RESOURCE_ACCESS_DENIED', 'The embedded document belongs to a different filesystem source.');
        }
        if (root.sourceHash !== snapshot.hash) {
          fail('RESOURCE_SOURCE_CHANGED', 'The file containing the embedded document has changed. Read its source path again.',
            { retryClass: 'changed-request' });
        }
        const registered = state;
        args = { ...args, source: embeddedOfficeSource({ ...args.source, version: snapshot.version }, registered.source,
          () => owner.registry.bytes(registered, 'source.bin')) };
        source = registered.source;
        embedded = true;
      }
      if (state.source.sourceIdentity !== source.sourceIdentity || state.source.world !== source.world || state.format === 'pdf' && state.source.scope !== source.scope) fail('RESOURCE_ACCESS_DENIED', 'The resource belongs to a different filesystem source.');
      if (!embedded && state.source.sourceHash !== snapshot.hash) {
        const rebound = await rebindWord(owner, args, parsed.route);
        if (rebound) return rebound;
        fail('RESOURCE_SOURCE_CHANGED', cursorSupplied(args.cursor) ? staleCursorMessage(basename(args.source.path.replaceAll('\\', '/')))
          : 'The source has changed; read its native path to establish a new revision.', { retryClass: 'changed-request' });
      }
      if (state.format !== args.format) fail('RESOURCE_ACCESS_DENIED', 'The resource source format does not match.');
      if (parsed.route.startsWith(RECALCULATED_WORKBOOK) && state.format !== 'xlsx') fail('INVALID_ARGUMENT', 'Recalculation requires an XLSX workbook.');
      const officeInputChanged = args.format !== 'pdf' && state.recipe.officeInputPolicy !== officeInputPolicy(args.format);
      if (officeInputChanged || (args.intent !== 'image' || isWord(args.format)) && state.recipe.version !== readingVersion(args.format)) {
        const rebound = await rebindWord(owner, args, parsed.route);
        if (rebound) return rebound;
        fail('RESOURCE_RECIPE_CHANGED', officeInputChanged
          ? 'The frozen Office representation uses an older input policy. Read the native path to establish a new representation.'
          : 'The frozen reading encoding differs from this deployment. Read the native path to establish a new representation.');
      }
    } else {
      args = {...args, format:await owner.service.detectSnapshotFormat(snapshot,args.format,args.signal,snapshotBytes)};
      const sharedRoutes = usesSharedRoutes(args.format);
      const selection = normalizeSelection(args.format, args.selection ?? {}, owner.config);
      args = { ...args, selection };
      const backend = args.intent === 'image' && !isWord(args.format) ? null : await owner.backendIdentity(args.format, args.signal);
      const recipe: ReadingRecipe = { version: readingVersion(args.format), selection: sharedRoutes ? null : selection ?? null,
        lineWidth: owner.config.maxLineChars,
        renderDpi: owner.config.renderDpi, officeInputPolicy: officeInputPolicy(args.format),
        grid: owner.config.grid ?? {}, backend, intent: sharedRoutes || isWord(args.format) ? 'text' : args.intent ?? 'text' };
      if (isWord(args.format)) {
        const generation = async (capability: 'convert' | 'convertTo') => {
          try { return (await owner.service.officeHost.bind(capability, args.signal)).generation; }
          catch (error) {
            aborted(args.signal);
            if (error instanceof DocumentError && error.code === 'DOCUMENT_BACKEND_UNAVAILABLE') return null;
            throw error;
          }
        };
        recipe.officeGeneration = await generation('convert');
        if (args.format === 'doc') recipe.normalizationGeneration = await generation('convertTo');
      }
      if (args.format === 'pdf') {
        recipe.lineWidth = owner.config.lineWidth ?? owner.config.maxLineChars;
        recipe.renderDpi = 0; recipe.officeInputPolicy = ''; recipe.grid = {};
      }
      const {scope: _scope,...wordSource}=source;
      const key = hash(jsonBytes({ source: isWord(args.format) ? wordSource : source,
        recipe: sharedRoutes ? { ...recipe, backend: null } : recipe }));
      state = await owner.registry.findOrCreate(key, source, args.format, recipe, { file: snapshot.file },
        selectedText && isEbook(args.format) ? 'reading.txt' : undefined);
      state = await owner.registry.assignAlias(state, async () => {
        const current = await args.source.stat(args.signal);
        if (!current || current.version !== snapshot.version) fail('SOURCE_CHANGED', 'Source changed before its alias could be registered.');
      }, args.signal);
    }
    if (usesSharedRoutes(args.format) && args.intent !== 'image' && !state.recipe.backend) {
      const backend = await owner.backendIdentity(args.format, args.signal);
      state = await owner.registry.locked(state.mount, current => {
        current.recipe.backend ??= backend;
        return current;
      }, args.signal);
    }
    const original = args.source;
    const registry = owner.registry, registered = state;
    const frozen = { ...original, version: snapshot.version, open: async function* (signal?: AbortSignal) {
      aborted(signal); bytes ??= await registry.bytes(registered, 'source.bin'); aborted(signal); yield bytes;
    } };
    if (borrowed && !embedded) owner.service.shareInputSnapshot(frozen, borrowed);
    return { state, source: frozen, args: { ...args, source: frozen } };
  } finally { if (!borrowed) await rm(snapshot.directory, { recursive: true, force: true }); }
}

export async function backendIdentity(owner: BackendIdentity, format: string, signal?: AbortSignal) {
  if (isEbook(format)) return (await ebookHealth(owner.config)).parseFingerprint;
  if (format === 'pdf') {
    const health = await owner.service.pdfTextHealth(signal);
    const fingerprint = health.pdfTextFingerprint ?? health.parseFingerprint;
    if (typeof fingerprint !== 'string' || !fingerprint) fail('WORKER_PROTOCOL', 'PDF native backend did not supply its identity.');
    return fingerprint;
  }
  const effectiveFormat = ({ doc: 'docx', ppt: 'pptx', xls: 'xlsx' } as Record<string, string>)[format] ?? format;
  const healthKey = format === 'doc' ? 'doc' : effectiveFormat;
  const cached = owner.health.get(healthKey);
  if (cached) return cached.fingerprint;
  return owner.flights.run(`backend-health:${healthKey}`, async sharedSignal => {
    let fingerprint: unknown;
    if (effectiveFormat === 'docx') {
      const word = await owner.service.wordReader.fingerprint(sharedSignal);
      fingerprint = format === 'doc' ? hash(jsonBytes([word, docReadingLimits(owner.config)])) : word;
    }
    else {
      const health = await (effectiveFormat === 'xlsx' ? owner.service.workbookWorker : owner.service.officeWorker).request('health', { config: owner.config, format: effectiveFormat }, { signal: sharedSignal, timeoutMs: owner.config.metadataTimeoutMs });
      fingerprint = effectiveFormat === 'xlsx' ? health.workbookFingerprint : health.parseFingerprint;
    }
    if (typeof fingerprint !== 'string' || !fingerprint) fail('WORKER_PROTOCOL', 'Worker did not supply a parser identity.');
    owner.health.set(healthKey, { fingerprint });
    return fingerprint;
  }, signal);
}
