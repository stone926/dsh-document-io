import { docReadingLimits } from './doc-reading-limits.js';
import type { ServiceArgs, Source, SourceSnapshot } from './service-types.js';
import { DOC_FIELD_VISIBILITY_PREPARATION } from './service-types.js';
import type { ResourceState, ResourceSource, ReadingRecipe, BoundResource } from './resource-types.js';
import { readFile, rm } from 'node:fs/promises';
import { parseResourceUri, hash, jsonBytes } from './resource-registry.js';
import { DocumentError, aborted } from './errors.js';
import { normalizeSelection } from './selection.js';
import { ebookHealth } from './ebook-reader.js';
import { isEbook, isPresentation, isWord, isWorkbook } from './document-formats.js';
import { ebookImageRoute, EBOOK_TEXT_BINDING_VERSION } from './ebook-image-cache.js';
import { fail } from './resource-projection-utils.js';
import type { DocumentResources } from './document-resources.js';
import { RECALCULATED_WORKBOOK } from './workbook-routes.js';
import { embeddedOfficeSource } from './embedded-office-resources.js';
import { IMAGE_RESOURCE_LEAF_PATTERN, isEmbeddedResourceMount, isImageResourceRoute, isPrivateResourceMount, resourceUri, VERSION_HISTORY_ROUTE, type ParsedResourceUri } from './resource-uri.js';
import type { Selection } from './grid-types.js';
import { currentRecoveryMode, RECOVERY_POLICY_VERSION, withRecoveryMode } from './recovery-policy.js';

export const READING_VERSION = 'reading-v5.5.0-native';
export const WORD_READING_VERSION = 'word-source-graph-v37';
export const readingVersion = (format: string) => format === 'pdf' ? 'pdf-document-text-v6' : isWord(format) ? WORD_READING_VERSION : isWorkbook(format) ? 'workbook-node-v5' : isPresentation(format) ? 'presentation-node-v12' : isEbook(format) ? EBOOK_TEXT_BINDING_VERSION : READING_VERSION;
const officeInputPolicy = (format: string) => format === 'doc' ? DOC_FIELD_VISIBILITY_PREPARATION : 'source-content-1';
const usesSharedRoutes = (format: string) => format === 'pdf' || isWorkbook(format) || isPresentation(format);

const locationKind = (format: string) => format === 'pdf' ? 'pdf-page' : isEbook(format) ? 'ebook-section' : isWorkbook(format) ? 'worksheet' : isPresentation(format) ? 'slide' : 'structural';

export function slideReadingIndex(format: string, route: string): number | undefined {
  const match = isPresentation(format) && /^slides\/([1-9]\d*)\//.exec(route);
  const index = match ? Number(match[1]) : undefined;
  return Number.isSafeInteger(index) ? index : undefined;
}

const pageImageRoute = new RegExp(String.raw`^(pages|slides)/([1-9]\d*)/${IMAGE_RESOURCE_LEAF_PATTERN}$`);
const worksheetImageRoute = new RegExp(String.raw`^(?:recalculated/)?sheets/([1-9]\d*)(?:/ranges/([A-Z]+[1-9]\d*)-([A-Z]+[1-9]\d*))?/${IMAGE_RESOURCE_LEAF_PATTERN}$`);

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
  if (!start || !end) return { sheet };
  return { sheet, range: start === end ? start : `${start}:${end}` };
}

type ResourceBinding = Pick<DocumentResources, 'service' | 'config' | 'registry' | 'backendIdentity'>;
type BackendIdentity = Pick<DocumentResources, 'service' | 'config' | 'flights' | 'health'>;

export function sourceDto(state: ResourceState, version?: number, useStableAlias = false) {
  const mount = state.alias ?? state.mount;
  return { displayPath: state.source.embedding?.root.sourcePath ?? state.source.sourcePath,
    format: state.format, mount, locationKind: locationKind(state.format),
    ...(version !== undefined && { version, ...(!useStableAlias && { versionRoot: resourceUri(mount, '', version) }) }) };
}

function publicAddress(uri: string, maxEmbeddedDepth?: number) {
  const parsed = parseResourceUri(uri, { maxEmbeddedDepth });
  if (isPrivateResourceMount(parsed.mount)) fail('INVALID_URI', 'Resources require their document alias.');
  return parsed;
}

async function loadResourceState(registry: ResourceBinding['registry'], mount: string, route: string,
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

export async function resolveResource(owner: Pick<DocumentResources, 'registry' | 'config'>, { uri, signal }: { uri: string; signal?: AbortSignal }) {
  const parsed = publicAddress(uri, owner.config?.maxEmbeddedDepth);
  const { mount, route } = parsed;
  if (route === 'reading.txt' && parsed.version === undefined) {
    const source = await owner.registry.workbookRootSource(mount, signal);
    if (source) return { ...(source.embedding?.root ?? source), format: 'xlsx', mount, route, resourceType: 'text' };
  }
  const resolved = await owner.registry.resolveVersion(mount, parsed.version, signal);
  const state = await loadResourceState(owner.registry, resolved.mount, route, ebookImageRoute(route) ? 'image' : 'text', signal);
  aborted(signal);
  if (mount !== state.alias) fail('INVALID_URI', 'Resources require their document alias.');
  const source = state.source.embedding?.root ?? state.source;
  if (route.startsWith(RECALCULATED_WORKBOOK) && !isWorkbook(state.format)) fail('INVALID_ARGUMENT', 'Recalculation requires an XLS or XLSX workbook.');
  return { ...source, format: state.format, mount, route, resourceType: isImageResourceRoute(route) ? 'image' : 'text' };
}

export const followsDocumentAlias = (parsed: ParsedResourceUri) =>
  parsed.version === undefined && !isEmbeddedResourceMount(parsed.mount);

function sourceChanged(): never {
  fail('RESOURCE_SOURCE_CHANGED', 'The document resource no longer matches the selected source. Read the native path or document URI again.',
    { retryClass: 'changed-request' });
}

function embeddedRoot(state: ResourceState, alias: string, source: ResourceSource) {
  const root = state.source.embedding?.root;
  if (state.alias !== alias || !root || root.sourceIdentity !== source.sourceIdentity || root.world !== source.world) {
    fail('RESOURCE_ACCESS_DENIED', 'The embedded document belongs to a different filesystem source.');
  }
  return root;
}

function archivedSource(original: Source, registered: ResourceState, liveVersion: string | undefined, read: () => Promise<Buffer>): Source {
  const version = `docio-archive:${registered.source.sourceHash}`;
  const isLive = async (signal?: AbortSignal) => {
    const current = await original.stat(signal);
    return current?.kind === 'file' && current.version === liveVersion;
  };
  return {
    ...original, version, size: registered.source.embedding?.bytes, isArchived: true,
    async stat(signal) {
      if (!await isLive(signal)) return undefined;
      const size = (await read()).byteLength;
      aborted(signal);
      return { kind: 'file', version, size };
    },
    async *open(signal, maximum) {
      aborted(signal);
      if (!await isLive(signal)) fail('SOURCE_CHANGED', 'The original file changed during this archived read. Read it again.');
      const data = await read();
      if (maximum !== undefined && data.byteLength > maximum) fail('TOO_LARGE', 'Archived input exceeds its byte limit.');
      aborted(signal);
      yield data;
    },
  };
}

interface BindingSnapshot {
  hash: string;
  version?: string;
  file?: string;
  readBytes: () => Promise<Buffer>;
  detectFormat: () => Promise<string>;
}

async function currentRevision(owner: ResourceBinding, args: ServiceArgs, source: ResourceSource, snapshot: BindingSnapshot,
  selectedText: boolean, missingAlias?: { mount: string; error: DocumentError }) {
  const format = await snapshot.detectFormat();
  const selection = normalizeSelection(format, args.selection ?? {}, owner.config);
  if (isEbook(format) && args.intent === 'image' && !args.resourceUri) {
    fail(
      'PAGE_TEXT_UNAVAILABLE',
      args.exportFormat
        ? 'Ebooks have no fixed physical page numbers. Export an embedded image URI as PNG.'
        : 'Ebooks have no fixed physical page numbers. Read an embedded image URI returned by the reading view.',
    );
  }
  const sharedRoutes = usesSharedRoutes(format);
  const backend = args.intent === 'image' && sharedRoutes ? null : await owner.backendIdentity(format, args.signal);
  const recipe: ReadingRecipe = {
    version: readingVersion(format), selection: sharedRoutes ? null : selection ?? null,
    recoveryMode: currentRecoveryMode(owner.config.recoveryMode), recoveryPolicyVersion: RECOVERY_POLICY_VERSION,
    lineWidth: format === 'pdf' ? owner.config.lineWidth : owner.config.readMaxLineLength,
    renderDpi: format === 'pdf' ? 0 : owner.config.renderDpi,
    officeInputPolicy: format === 'pdf' ? '' : officeInputPolicy(format),
    grid: format === 'pdf' ? {} : owner.config.grid, backend, intent: 'text',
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
  const payloadSource = snapshot.file ? { file: snapshot.file } : () => snapshot.readBytes();
  const register = (keyRecipe: ReadingRecipe, retryAfter?: string) => owner.registry.findOrCreate(
    hash(jsonBytes({ source: format === 'pdf' ? source : sharedSource, recipe: keyRecipe, ...(retryAfter && { retryAfter }) })),
    source, format, recipe, payloadSource, selectedText && isEbook(format) ? 'reading.txt' : undefined);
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
  if (format === 'doc' && registered.word?.retryNormalization && registered.alias) {
    const head = await owner.registry.load(registered.alias, args.signal).catch(error => {
      if (!(error instanceof DocumentError) || error.reason !== 'alias-not-registered') throw error;
    });
    if (head?.format === format && head.source.sourceIdentity === source.sourceIdentity && head.source.world === source.world
      && head.source.sourceHash === source.sourceHash && hash(jsonBytes(head.recipe)) === hash(jsonBytes(recipe))) {
      registered = head;
    }
    if (registered.word?.retryNormalization && selectedText && !args.resourceUri && !args.exportFormat && (args.offset ?? 1) === 1) {
      registered = await register(recipe, registered.mount);
    }
  }
  if (missingAlias && registered.alias !== missingAlias.mount) throw missingAlias.error;
  const selected = await owner.registry.assignAliasVersion(registered, async () => {
    const current = await args.source.stat(args.signal);
    if (!current || current.version !== snapshot.version) fail('SOURCE_CHANGED', 'Source changed before its alias could be registered.');
  }, args.signal, sharedRoutes && args.intent === 'image', args.source.isArchived,
  version => register(recipe, `version-${version}`));
  return { ...selected, args: { ...args, format, selection } };
}

export function bindResource(owner: ResourceBinding, args: ServiceArgs, selectedText = false): Promise<BoundResource> {
  const mode = args.recoveryMode ?? currentRecoveryMode(owner.config.recoveryMode);
  return withRecoveryMode(mode, () => bindInRecoveryMode(owner, args, selectedText));
}

async function bindInRecoveryMode(owner: ResourceBinding, args: ServiceArgs, selectedText: boolean): Promise<BoundResource> {
  aborted(args.signal);
  const parsed = args.resourceUri ? publicAddress(args.resourceUri, owner.config.maxEmbeddedDepth) : undefined;
  if (parsed?.route === VERSION_HISTORY_ROUTE) fail('RESOURCE_TYPE_MISMATCH', 'The version list is available as a text reading.');
  const followsAlias = parsed && parsed.version === undefined && args.expectedResourceMount === undefined;
  const refresh = followsAlias && followsDocumentAlias(parsed);
  const borrowed = owner.service.routedSnapshot?.(args.source);
  const verified = !borrowed && typeof owner.service.authorizeVerifiedSource === 'function'
    ? await owner.service.authorizeVerifiedSource(args.source, args.signal)
    : undefined;
  let ownedSnapshot: SourceSnapshot | undefined = !borrowed && !verified
    ? await owner.service.snapshot(args.source, args.format, args.signal)
    : undefined;
  let materializedPromise: Promise<SourceSnapshot> | undefined;
  const materialize = async (): Promise<SourceSnapshot> => {
    if (borrowed) return borrowed;
    if (ownedSnapshot) return ownedSnapshot;
    materializedPromise ??= owner.service.snapshot(args.source, verified?.format ?? args.format, args.signal).then(snap => {
      ownedSnapshot = snap;
      if (verified && snap.hash !== verified.hash) {
        fail('SOURCE_CHANGED', 'Source changed before its snapshot could be materialized.');
      }
      return snap;
    });
    return materializedPromise;
  };
  let snapshotData: Promise<Buffer> | undefined;
  const readBytes = () => snapshotData ??= materialize().then(snap => readFile(snap.file));
  const initialSnapshot = borrowed ?? ownedSnapshot;
  const snapshot: BindingSnapshot = {
    hash: verified?.hash ?? initialSnapshot!.hash,
    version: verified?.version ?? initialSnapshot!.version,
    ...(initialSnapshot ? { file: initialSnapshot.file } : {}),
    readBytes,
    detectFormat: async () => verified?.format
      ?? owner.service.detectSnapshotFormat(await materialize(), args.format, args.signal, readBytes),
  };
  let revisionSnapshot = snapshot;
  try {
    let source: ResourceSource = { sourcePath: args.source.path, sourceIdentity: args.source.identity, sourceHash: snapshot.hash,
      scope: args.source.scope ?? 'host-private', world: args.source.world ?? 'host-private',
      ...(args.source.embedding && { embedding: args.source.embedding }) };
    let embedded = false, archived = false;
    let restoreEmbedded = false;
    let selected: { state: ResourceState; version: number } | undefined;
    let missingAlias: { mount: string; error: DocumentError } | undefined;
    const { source: originalSource } = args;
    const load = (mount: string, route: string) => loadResourceState(owner.registry, mount, route,
      args.intent === 'image' ? 'image' : selectedText ? 'text' : 'full', args.signal);
    if (parsed) {
      try {
        const { mount, version } = await owner.registry.resolveVersion(parsed.mount, parsed.version, args.signal);
        selected = { state: await load(mount, parsed.route), version };
      } catch (error) {
        if (!refresh || !(error instanceof DocumentError)
          || error.reason !== 'alias-not-registered') throw error;
        missingAlias = { mount: parsed.mount, error };
      }
    }
    if (parsed && selected) {
      let { state } = selected;
      if (parsed.mount !== state.alias) fail('INVALID_URI', 'Resources require their document alias.');
      if (state.source.embedding) {
        const root = embeddedRoot(state, parsed.mount, source);
        archived = root.sourceHash !== snapshot.hash;
        if (archived && parsed.version === undefined) {
          const candidate = args.expectedResourceMount === undefined && await owner.registry.resolveEmbeddedRoot(parsed.mount, snapshot.hash, args.signal);
          if (!candidate) {
            fail('RESOURCE_SOURCE_CHANGED', 'The file containing the embedded document has changed. Read its source path again.',
              { retryClass: 'changed-request' });
          }
          state = await load(candidate.mount, parsed.route);
          if (embeddedRoot(state, parsed.mount, source).sourceHash !== snapshot.hash) {
            fail('RESOURCE_REPRODUCTION_MISMATCH', 'The embedded document registration does not match the authorized file.');
          }
          selected = { state, version: candidate.version };
          archived = false;
          restoreEmbedded = true;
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
      if (!embedded && state.source.sourceHash !== snapshot.hash && parsed.version === undefined) {
        if (!refresh) sourceChanged();
        selected = undefined;
      } else {
        if (!embedded) archived = state.source.sourceHash !== snapshot.hash;
        const officeInputChanged = args.format !== 'pdf' && state.recipe.officeInputPolicy !== officeInputPolicy(args.format);
        const recipeChanged = state.recipe.version !== readingVersion(args.format);
        const recoveryChanged = state.recipe.recoveryMode !== currentRecoveryMode()
          || state.recipe.recoveryPolicyVersion !== RECOVERY_POLICY_VERSION;
        if (officeInputChanged || recipeChanged) {
          if (!refresh) fail('RESOURCE_RECIPE_CHANGED', officeInputChanged
            ? 'The frozen Office representation uses an older input policy. Read the native path to establish a new representation.'
            : 'The frozen reading encoding differs from this deployment. Read the native path to establish a new representation.');
          selected = undefined;
        }
        if (followsAlias && recoveryChanged) {
          if (embedded) {
            const stagedSource = state;
            revisionSnapshot = { hash: state.source.sourceHash, version: snapshot.version,
              readBytes: () => owner.registry.bytes(stagedSource, 'source.bin'), detectFormat: async () => stagedSource.format };
            restoreEmbedded = false;
          }
          selected = undefined;
        }
      }
    }
    const refreshed = !selected && parsed !== undefined;
    if (!selected) {
      const current = await currentRevision(owner, args, source, revisionSnapshot, selectedText, missingAlias);
      selected = current;
      args = current.args;
      if (parsed && current.state.alias !== parsed.mount) sourceChanged();
    }
    let { state } = selected;
    if (initialSnapshot && !embedded && !archived && typeof owner.service.rememberVerifiedSource === 'function') {
      owner.service.rememberVerifiedSource(originalSource, initialSnapshot, state.format);
    }
    if (args.expectedResourceMount !== undefined && state.mount !== args.expectedResourceMount) sourceChanged();
    if (restoreEmbedded) {
      selected = await owner.registry.assignAliasVersion(state, async () => {
        const current = await originalSource.stat(args.signal);
        if (current?.kind !== 'file' || current.version !== snapshot.version
          || (originalSource.size !== undefined && current.size !== originalSource.size)) {
          fail('SOURCE_CHANGED', 'The file containing the embedded document changed during this read.');
        }
      }, args.signal);
      state = selected.state;
      if (state.alias !== parsed?.mount) sourceChanged();
    }
    if (!archived && parsed?.version !== undefined && isPresentation(state.format)) {
      archived = await owner.registry.version(parsed.mount, args.signal) !== parsed.version;
    }
    if (parsed?.route.startsWith(RECALCULATED_WORKBOOK) && !isWorkbook(state.format)) {
      fail('INVALID_ARGUMENT', 'Recalculation requires an XLS or XLSX workbook.');
    }
    const recoveryMode = state.recipe.recoveryMode ?? 'strict';
    if (usesSharedRoutes(args.format) && args.intent !== 'image' && !state.recipe.backend) {
      const backend = await withRecoveryMode(recoveryMode, () => owner.backendIdentity(args.format, args.signal));
      state = await owner.registry.locked(state.mount, current => {
        current.recipe.backend ??= backend;
        return current;
      }, args.signal);
    }
    const original = args.source;
    const registry = owner.registry, registered = state;
    let stored: Promise<Buffer> | undefined;
    const read = () => stored ??= registry.bytes(registered, 'source.bin');
    const frozen: Source = archived ? archivedSource(original, registered, snapshot.version, read)
      : { ...original, authorizeContent: undefined, version: snapshot.version, open: async function* (signal?: AbortSignal) {
        aborted(signal); const data = await read(); aborted(signal); yield data;
      } };
    if (borrowed && !embedded && !archived) owner.service.shareInputSnapshot(frozen, borrowed);
    const useStableAlias = args.modelRead && parsed?.version === undefined
      && !await registry.hasSourceChanged(state.alias ?? state.mount, args.signal);
    return { state, source: frozen, args: { ...args, source: frozen, recoveryMode }, version: selected.version,
      ...(useStableAlias && { useStableAlias: true }), ...(refreshed && { refreshed: true }) };
  } finally { if (ownedSnapshot) await rm(ownedSnapshot.directory, { recursive: true, force: true }); }
}

export async function backendIdentity(owner: BackendIdentity, format: string, signal?: AbortSignal) {
  const recoveryMode = currentRecoveryMode(owner.config.recoveryMode);
  if (isEbook(format)) return (await ebookHealth({ ...owner.config, recoveryMode })).parseFingerprint;
  if (format === 'pdf') {
    const health = await owner.service.pdfTextHealth(signal, recoveryMode);
    const fingerprint = health.pdfTextFingerprint ?? health.parseFingerprint;
    if (typeof fingerprint !== 'string' || !fingerprint) fail('WORKER_PROTOCOL', 'PDF native backend did not supply its identity.');
    return fingerprint;
  }
  const effectiveFormat = ({ doc: 'docx', ppt: 'pptx', xls: 'xlsx' } as Record<string, string>)[format] ?? format;
  const healthKey = `${format === 'doc' ? 'doc' : effectiveFormat}:${recoveryMode}`;
  const cached = owner.health.get(healthKey);
  if (cached) return cached.fingerprint;
  return owner.flights.run(`backend-health:${healthKey}`, async sharedSignal => {
    let fingerprint: unknown;
    if (effectiveFormat === 'docx') {
      const word = await withRecoveryMode(recoveryMode, () => owner.service.wordReader.fingerprint(sharedSignal));
      fingerprint = format === 'doc' ? hash(jsonBytes([word, docReadingLimits(owner.config)])) : word;
    }
    else {
      const health = await (effectiveFormat === 'xlsx' ? owner.service.workbookWorker : owner.service.officeWorker).request('health', {
        config: owner.config, format: effectiveFormat, recoveryMode,
      }, { signal: sharedSignal, timeoutMs: owner.config.metadataTimeoutMs });
      fingerprint = effectiveFormat === 'xlsx' ? health.workbookFingerprint : health.parseFingerprint;
    }
    if (typeof fingerprint !== 'string' || !fingerprint) fail('WORKER_PROTOCOL', 'Worker did not supply a parser identity.');
    owner.health.set(healthKey, { fingerprint });
    return fingerprint;
  }, signal);
}
