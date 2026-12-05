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
import { RECALCULATED_WORKBOOK } from './workbook-routes.js';
import { embeddedOfficeSource } from './embedded-office-resources.js';
import { IMAGE_RESOURCE_LEAF_PATTERN, isEmbeddedResourceMount, isImageResourceRoute, isPrivateResourceMount, type ParsedResourceUri } from './resource-uri.js';
import type { Selection } from './grid-types.js';

export const READING_VERSION = 'reading-v5.5.0-native';
export const WORD_READING_VERSION = 'word-source-graph-v36';
export const readingVersion = (format: string) => format === 'pdf' ? 'pdf-document-text-v5' : isWord(format) ? WORD_READING_VERSION : isWorkbook(format) ? 'workbook-node-v4' : isPresentation(format) ? 'presentation-node-v10' : isEbook(format) ? EBOOK_TEXT_BINDING_VERSION : READING_VERSION;
const officeInputPolicy = (format: string) => format === 'doc' ? DOC_FIELD_VISIBILITY_PREPARATION : 'source-content-1';
const usesSharedRoutes = (format: string) => format === 'pdf' || isWorkbook(format) || isPresentation(format);

const locationKind = (format: string) => format === 'pdf' ? 'pdf-page' : isEbook(format) ? 'ebook-section' : isWorkbook(format) ? 'worksheet' : isPresentation(format) ? 'slide' : 'structural';

export function slideReadingIndex(format: string, route: string): number | undefined {
  const match = isPresentation(format) && /^slides\/([1-9]\d*)\//.exec(route);
  const index = match ? Number(match[1]) : undefined;
  return Number.isSafeInteger(index) ? index : undefined;
}

const pageImageRoute = new RegExp(String.raw`^(pages|slides)/([1-9]\d*)/${IMAGE_RESOURCE_LEAF_PATTERN}$`);
const worksheetImageRoute = new RegExp(String.raw`^sheets/s([1-9]\d*)/ranges/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*)/${IMAGE_RESOURCE_LEAF_PATTERN}$`);

export function pageImageIndex(format: string, route: string): number | undefined {
  const match = pageImageRoute.exec(route);
  const family = isPresentation(format) ? 'slides' : format === 'pdf' || isWorkbook(format) ? 'pages' : undefined;
  if (!match || match[1] !== family) return undefined;
  const index = Number(match[2]);
  return Number.isSafeInteger(index) ? index : undefined;
}

export function worksheetImageSelection(state: ResourceState, route: string): Selection | undefined {
  if (!isWorkbook(state.format)) return undefined;
  const match = worksheetImageRoute.exec(route);
  if (!match) return undefined;
  const [, index, start, end] = match;
  const sheet = state.workbook?.sheetNames[Number(index) - 1];
  if (!sheet) return undefined;
  return { sheet, range: start === end ? start! : `${start}:${end}` };
}

type ResourceBinding = Pick<DocumentResources, 'service' | 'config' | 'registry' | 'backendIdentity'>;
type BackendIdentity = Pick<DocumentResources, 'service' | 'config' | 'flights' | 'health'>;

export function sourceDto(state: ResourceState, registry: ResourceBinding['registry']) {
  return { displayPath: state.source.embedding?.root.sourcePath ?? state.source.sourcePath,
    format: state.format, mount: state.alias ?? state.mount, locationKind: locationKind(state.format),
    ...(state.alias && /^[0-9a-f]{64}$/.test(state.key) && { revisionRoot: registry.revisionUri(state, '') }) };
}

function publicAddress(uri: string) {
  const parsed = parseResourceUri(uri);
  if (isPrivateResourceMount(parsed.mount)) fail('INVALID_URI', 'Resources require their document alias.');
  return parsed;
}

async function loadRevision(registry: ResourceBinding['registry'], { mount, route }: ParsedResourceUri,
  mode: 'image' | 'text' | 'full', signal?: AbortSignal) {
  if (mode === 'full') return registry.load(mount, signal);
  try {
    return mode === 'image' ? await registry.loadImage(mount, route, signal) : await registry.loadText(mount, route, signal);
  } catch (error) {
    if (!(error instanceof DocumentError) || error.reason === 'alias-not-registered'
      || error.code !== 'DOCUMENT_RESOURCE_NOT_FOUND') throw error;
    return registry.load(mount, signal);
  }
}

export async function resolveResource(owner: Pick<DocumentResources, 'registry'>, { uri, signal }: { uri: string; signal?: AbortSignal }) {
  const parsed = publicAddress(uri);
  const { mount, route } = parsed;
  if (route === 'reading.txt' && !parsed.revision) {
    const source = await owner.registry.workbookRootSource(mount, signal);
    if (source) return { ...(source.embedding?.root ?? source), format: 'xlsx', mount, route, resourceType: 'text' };
  }
  const state = await loadRevision(owner.registry, parsed, ebookImageRoute(route) ? 'image' : 'text', signal);
  aborted(signal);
  if (mount !== state.alias) fail('INVALID_URI', 'Resources require their document alias.');
  const source = state.source.embedding?.root ?? state.source;
  if (route.startsWith(RECALCULATED_WORKBOOK) && state.format !== 'xlsx') fail('INVALID_ARGUMENT', 'Recalculation requires an XLSX workbook.');
  return { ...source, format: state.format, mount, route, resourceType: isImageResourceRoute(route) ? 'image' : 'text' };
}

export const followsDocumentAlias = (parsed: ParsedResourceUri, cursor?: string) =>
  !parsed.revision && !isEmbeddedResourceMount(parsed.mount) && !cursorSupplied(cursor);

function sourceChanged(args: ServiceArgs): never {
  fail('RESOURCE_SOURCE_CHANGED', cursorSupplied(args.cursor) ? staleCursorMessage(basename(args.source.path.replaceAll('\\', '/')))
    : 'The requested revision no longer matches the source. Read the native path or current document URI again.', { retryClass: 'changed-request' });
}

async function currentRevision(owner: ResourceBinding, args: ServiceArgs, source: ResourceSource, snapshot: SourceSnapshot,
  snapshotBytes: () => Promise<Buffer>, selectedText: boolean, missingAlias?: { mount: string; error: DocumentError }) {
  const format = await owner.service.detectSnapshotFormat(snapshot, args.format, args.signal, snapshotBytes);
  const selection = normalizeSelection(format, args.selection ?? {}, owner.config);
  if (isEbook(format) && args.intent === 'image' && !args.resourceUri) {
    fail('PAGE_TEXT_UNAVAILABLE', 'Ebooks have no fixed physical page numbers. Read an embedded image URI returned by the reading view.');
  }
  const sharedRoutes = usesSharedRoutes(format);
  const backend = args.intent === 'image' && sharedRoutes ? null : await owner.backendIdentity(format, args.signal);
  const recipe: ReadingRecipe = {
    version: readingVersion(format), selection: sharedRoutes ? null : selection ?? null,
    lineWidth: format === 'pdf' ? owner.config.lineWidth ?? owner.config.maxLineChars : owner.config.maxLineChars,
    renderDpi: format === 'pdf' ? 0 : owner.config.renderDpi,
    officeInputPolicy: format === 'pdf' ? '' : officeInputPolicy(format),
    grid: format === 'pdf' ? {} : owner.config.grid ?? {}, backend, intent: 'text',
  };
  if (isWord(format)) {
    const generation = async (capability: 'convert' | 'convertTo') => {
      try { return (await owner.service.officeHost.bind(capability, args.signal)).generation; }
      catch (error) {
        aborted(args.signal);
        if (error instanceof DocumentError && error.code === 'DOCUMENT_BACKEND_UNAVAILABLE') return null;
        throw error;
      }
    };
    recipe.officeGeneration = await generation('convert');
    if (format === 'doc') recipe.normalizationGeneration = await generation('convertTo');
  }
  const { scope: _scope, ...sharedSource } = source;
  const register = (keyRecipe: ReadingRecipe) => owner.registry.findOrCreate(
    hash(jsonBytes({ source: format === 'pdf' ? source : sharedSource, recipe: keyRecipe })),
    source, format, recipe, { file: snapshot.file }, selectedText && isEbook(format) ? 'reading.txt' : undefined);
  let registered = await register(sharedRoutes ? { ...recipe, backend: null } : recipe);
  if (sharedRoutes && backend) {
    if (!registered.recipe.backend) {
      registered = await owner.registry.locked(registered.mount, current => {
        current.recipe.backend ??= backend;
        return current;
      }, args.signal);
    }
    if (registered.recipe.backend !== backend) registered = await register(recipe);
  }
  if (missingAlias && registered.alias !== missingAlias.mount) throw missingAlias.error;
  const state = await owner.registry.assignAlias(registered, async () => {
    const current = await args.source.stat(args.signal);
    if (!current || current.version !== snapshot.version) fail('SOURCE_CHANGED', 'Source changed before its alias could be registered.');
  }, args.signal, sharedRoutes && args.intent === 'image');
  return { state, args: { ...args, format, selection } };
}

export async function bindResource(owner: ResourceBinding, args: ServiceArgs, selectedText = false): Promise<BoundResource> {
  aborted(args.signal);
  const parsed = args.resourceUri ? publicAddress(args.resourceUri) : undefined;
  const borrowed = owner.service.routedSnapshot?.(args.source);
  const snapshot = borrowed ?? await owner.service.snapshot(args.source, args.format, args.signal);
  try {
    let bytes: Buffer | undefined;
    const snapshotBytes = async () => bytes ??= await readFile(snapshot.file);
    let source: ResourceSource = { sourcePath: args.source.path, sourceIdentity: args.source.identity, sourceHash: snapshot.hash,
      scope: args.source.scope ?? 'host-private', world: args.source.world ?? 'host-private',
      ...(args.source.embedding && { embedding: args.source.embedding }) };
    let embedded = false;
    let state: ResourceState | undefined;
    let missingAlias: { mount: string; error: DocumentError } | undefined;
    if (parsed) {
      try {
        state = await loadRevision(owner.registry, parsed, args.intent === 'image' ? 'image' : selectedText ? 'text' : 'full', args.signal);
      } catch (error) {
        if (!followsDocumentAlias(parsed, args.cursor) || !(error instanceof DocumentError)
          || error.reason !== 'alias-not-registered') throw error;
        missingAlias = { mount: parsed.mount, error };
      }
    }
    if (parsed && state) {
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
      if (state.source.sourceIdentity !== source.sourceIdentity || state.source.world !== source.world
        || state.format === 'pdf' && state.source.scope !== source.scope) {
        fail('RESOURCE_ACCESS_DENIED', 'The resource belongs to a different filesystem source.');
      }
      if (state.format !== args.format) fail('RESOURCE_ACCESS_DENIED', 'The resource source format does not match.');
      if (parsed.revision && state.key.slice(0, 32) !== parsed.revision) sourceChanged(args);
      const refresh = followsDocumentAlias(parsed, args.cursor);
      if (!embedded && state.source.sourceHash !== snapshot.hash) {
        if (!refresh) sourceChanged(args);
        state = undefined;
      } else {
        const officeInputChanged = args.format !== 'pdf' && state.recipe.officeInputPolicy !== officeInputPolicy(args.format);
        const recipeChanged = state.recipe.version !== readingVersion(args.format);
        if (officeInputChanged || recipeChanged) {
          if (!refresh) fail('RESOURCE_RECIPE_CHANGED', officeInputChanged
            ? 'The frozen Office representation uses an older input policy. Read the native path to establish a new representation.'
            : 'The frozen reading encoding differs from this deployment. Read the native path to establish a new representation.');
          state = undefined;
        }
      }
    }
    const refreshed = !state && parsed !== undefined;
    if (!state) {
      ({ state, args } = await currentRevision(owner, args, source, snapshot, snapshotBytes, selectedText, missingAlias));
      if (parsed && state.alias !== parsed.mount) sourceChanged(args);
    }
    if (parsed?.route.startsWith(RECALCULATED_WORKBOOK) && state.format !== 'xlsx') {
      fail('INVALID_ARGUMENT', 'Recalculation requires an XLSX workbook.');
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
    return { state, source: frozen, args: { ...args, source: frozen }, ...(refreshed && { refreshed: true }) };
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
